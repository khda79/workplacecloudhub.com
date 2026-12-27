#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the MSI and MSIX line-of-business apps: identity of the original files, backup in the
    package library, creation of the app from the library, interruption and resume. The files are fictitious
    and are never installed; the simulated Intune publishes them with a key that nobody keeps, as the
    portal does. No network request.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Core', 'Catalog', 'Graph', 'Adapters', 'Protection', 'Installers', 'Packages', 'Backup', 'Mapping', 'Restore')) {
        Import-Module (Join-Path $script:AppRoot ('Modules\{0}SmartM365.IntuneBackupRecovery.{1}.psm1' -f $(if ($module -eq 'Adapters') { 'Adapters\' } else { '' }), $module)) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    $script:LogLines = [Collections.Generic.List[string]]::new()
    Set-IbrLogSink -Sink { param($Line) $script:LogLines.Add([string]$Line) } -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    InModuleScope SmartM365.IntuneBackupRecovery.Packages { $script:IbrUploadBlockSize = 20000; $script:IbrPollCount = 5 }
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:Tenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:Apps = '/beta/deviceAppManagement/mobileApps'
    $script:Protection = New-TestProtection
    $script:Folder = Join-Path $TestDrive 'packages'
    $script:MsiFile = New-TestMsi -Path (Join-Path $script:Folder 'renamed by the user.msi') -Service
    $script:MsixFile = New-TestMsix -Path (Join-Path $script:Folder 'sub\ContosoTest.msix')
    # The manifest that the portal gave to Intune: its own words come back in the backup.
    $script:MsiManifest = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('<MobileMsiData MsiExecutionContext="Any" MsiRequiresReboot="false" MsiUpgradeCode="{A3E1D6C4-2B7F-4A90-8C35-6E9F1B2D4C78}" MsiIsMachineInstall="true" MsiIsUserInstall="false" MsiIncludesServices="false" MsiContainsSystemRegistryKeys="false" MsiContainsSystemFolders="false"></MobileMsiData>'))
    $script:Ids = @{ msi = 'a0000031-c8d9-4e0f-b1a2-b3c4d5e6f731'; msix = 'a0000032-c8d9-4e0f-b1a2-b3c4d5e6f732' }
    $script:Names = @{ msi = 'Contoso MSI app'; msix = 'Contoso MSIX app' }

    function Reset-TestTarget {
        Initialize-IbrFakeWritableGraph -Empty -Groups @(@{ id = 'b2000002-0000-4000-8000-000000000002'; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'contoso-devices-pilot'; securityEnabled = $true; mailEnabled = $false; groupTypes = @('DynamicMembership') })
        Enable-TestContentUpload
    }

    # Tenant with one MSI app and one MSIX app, published from the files of the folder.
    function Set-TestTenant([scriptblock]$Change = { }, [string]$Msi = $script:MsiFile.FullName, [string]$Msix = $script:MsixFile.FullName, [string]$MsiManifest = $script:MsiManifest, [switch]$Dependency) {
        Reset-TestTarget
        $common = { param($Kind) [ordered]@{ '@odata.type' = ''; id = $script:Ids[$Kind]; displayName = $script:Names[$Kind]; description = 'Contoso'; publisher = 'Contoso'; largeIcon = $null; isFeatured = $false; notes = $null; roleScopeTagIds = @('0'); createdDateTime = '2026-11-02T08:15:30Z'; lastModifiedDateTime = '2026-11-02T08:15:30Z'; uploadState = 1; publishingState = 'published'; isAssigned = $true; dependentAppCount = 0; supersedingAppCount = 0; supersededAppCount = 0; committedContentVersion = '1'; size = 1000 } }
        $one = & $common 'msi'; $one['@odata.type'] = '#microsoft.graph.windowsMobileMSI'
        foreach ($pair in @(@('fileName', 'contoso.msi'), @('commandLine', '/q'), @('productCode', '{5F0C3B2A-6D41-4E8B-9A57-2C1D7E3F9B10}'), @('productVersion', '1.2.3'), @('identityVersion', '1.2.3'), @('ignoreVersionDetection', $false), @('useDeviceContext', $true))) { $one[$pair[0]] = $pair[1] }
        $two = & $common 'msix'; $two['@odata.type'] = '#microsoft.graph.windowsUniversalAppX'
        foreach ($pair in @(@('fileName', 'ContosoTest.msix'), @('applicableArchitectures', 'x64'), @('applicableDeviceTypes', 'desktop'), @('identityName', 'Contoso.TestApp'), @('identityPublisherHash', (Get-IbrPublisherHash -Publisher 'CN=Contoso Test')), @('identityResourceIdentifier', ''), @('isBundle', $false), @('identityVersion', '1.0.0.0'), @('minimumSupportedOperatingSystem', [ordered]@{ v10_0 = $true }))) { $two[$pair[0]] = $pair[1] }
        & $Change $one $two
        $script:IbrFakeStore.Collections['beta /deviceAppManagement/mobileApps'] = [ordered]@{ $script:Ids.msi = $one; $script:Ids.msix = $two }
        foreach ($id in $script:Ids.Values) {
            Set-IbrFakeChildList -ItemKey "beta /deviceAppManagement/mobileApps/$id" -Suffix 'assignments' -Values @([ordered]@{ '@odata.type' = '#microsoft.graph.mobileAppAssignment'; id = 'as1'; intent = 'required'; source = 'direct'; settings = $null; target = [ordered]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'b2000002-0000-4000-8000-000000000002' } })
            foreach ($suffix in 'relationships', 'categories') { Set-IbrFakeChildList -ItemKey "beta /deviceAppManagement/mobileApps/$id" -Suffix $suffix -Values @() }
        }
        Publish-TestInstaller -AppId $script:Ids.msi -Path $Msi -Manifest $MsiManifest
        Publish-TestInstaller -AppId $script:Ids.msix -Path $Msix
        if ($Dependency) { Publish-TestInstaller -AppId $script:Ids.msix -Path $script:MsixFile.FullName -Dependency }
    }

    function Invoke-TestBackup([string]$Name, [string]$Source = $script:Folder, $Protection = $script:Protection) {
        $result = Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog -Key AppWithContent) -BackupRoot (Join-Path $TestDrive "$Name-backups") -TenantId $script:Tenant -Protection $Protection -PackageStore (Join-Path $TestDrive "$Name-store") -PackageSource $Source
        return $result
    }
    function Get-TestEntry($Backup, [string]$Kind) { @($Backup.Packages | Where-Object displayName -eq $script:Names[$Kind])[0] }

    function Get-TestSource([string]$Path, [string]$Store) {
        $source = Open-IbrBackupSource -Path $Path -Catalog $script:Catalog -Protection $script:Protection
        [void](Enable-IbrPackageRestore -Source $source -StoreRoot $Store -Protection $script:Protection)
        return $source
    }
    function Get-TestPlan($Source, [string]$Mode = 'MissingOnly') {
        $types = @($script:Catalog.types | Where-Object { $_.referenceKind -in @('App', 'ScopeTag', 'AppCategory') })
        $script:Map = New-IbrReferenceMap -Source $Source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types $types) -TargetTenantId '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
        return (New-IbrRestorePlan -Source $Source -Catalog $script:Catalog -Map $script:Map -Mode $Mode -TargetEnvironment 'Test' -AllowUnvalidatedTypes)
    }
    function Invoke-TestRun($Source, $Plan, [string]$Resume = '') {
        if ($Resume) { $preview = Get-IbrResumePreview -Plan $Plan -Source $Source -Catalog $script:Catalog -Map $script:Map -RunFolder $Resume -TargetEnvironment Test; $script:Preview = $preview.Items; $writes = $preview.Writes }
        else { $script:Preview = @(Get-IbrPlanChangePreview -Plan $Plan -Source $Source -Map $script:Map); $writes = Get-IbrPlanWritePattern -Plan $Plan -Source $Source -Preview $script:Preview }
        Set-IbrGraphWritePolicy -AllowedPattern $writes.Allowed -CreatePattern $writes.Create -Confirm:$false
        try {
            $run = Invoke-IbrRestorePlan -Plan $Plan -Source $Source -Catalog $script:Catalog -Map $script:Map -RunRoot (Join-Path $TestDrive 'runs') -ResumeRunFolder $Resume -AssignmentVerifyDelaySeconds @(0) -Confirm:$false
            $script:Refused = @((Get-IbrGraphWritePolicyState).Refused)
            return $run
        }
        finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
    }
    function Get-TestApp([string]$Kind) { @(Get-IbrFakeStoredItem -CollectionPath '/deviceAppManagement/mobileApps' | Where-Object { $_['displayName'] -eq $script:Names[$Kind] }) }
}

AfterAll { Clear-IbrFakeGraph; Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false; Set-IbrContentTransport -Transport $null -UploadTransport $null -Confirm:$false }

Describe 'Identity of an original file' {
    It 'reads an MSI and releases the file' {
        $copy = Join-Path $TestDrive 'read\one.msi'
        $null = New-TestMsi -Path $copy -Service
        $identity = Read-IbrInstallerIdentity -Path $copy
        $identity.ProductCode | Should -Be '{5F0C3B2A-6D41-4E8B-9A57-2C1D7E3F9B10}'
        $identity.Version | Should -Be '1.2.3'
        $xml = [xml][Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($identity.Manifest))
        $xml.MobileMsiData.MsiUpgradeCode | Should -Be '{A3E1D6C4-2B7F-4A90-8C35-6E9F1B2D4C78}'
        $xml.MobileMsiData.MsiExecutionContext | Should -Be 'System'
        $xml.MobileMsiData.MsiIncludesServices | Should -Be 'true'
        { Remove-Item -LiteralPath $copy -ErrorAction Stop } | Should -Not -Throw
    }

    It 'tells the context of an MSI (ALLUSERS=<AllUsers>)' -ForEach @(@{ AllUsers = ''; Context = 'User' }, @{ AllUsers = '1'; Context = 'System' }, @{ AllUsers = '2'; Context = 'Any' }) {
        $file = New-TestMsi -Path (Join-Path $TestDrive "context$AllUsers\one.msi") -AllUsers $AllUsers
        ([xml][Text.Encoding]::UTF8.GetString([Convert]::FromBase64String((Read-IbrInstallerIdentity -Path $file.FullName).Manifest))).MobileMsiData.MsiExecutionContext | Should -Be $Context
    }

    It 'reads an MSIX and a bundle, with the publisher id of Windows' {
        # Known value: every Microsoft package has this family name suffix.
        Get-IbrPublisherHash -Publisher 'CN=Microsoft Corporation, O=Microsoft Corporation, L=Redmond, S=Washington, C=US' | Should -Be '8wekyb3d8bbwe'
        $identity = Read-IbrInstallerIdentity -Path $script:MsixFile.FullName
        $identity.Name | Should -Be 'Contoso.TestApp'
        $identity.Architectures | Should -Be 'x64'
        $identity.IsBundle | Should -BeFalse
        [Text.Encoding]::ASCII.GetString([Convert]::FromBase64String($identity.Manifest)) | Should -Be 'ContosoTest.msix'
        $bundle = Read-IbrInstallerIdentity -Path (New-TestMsix -Path (Join-Path $TestDrive 'read\two.msixbundle') -Bundle -Architecture 'arm64').FullName
        $bundle.IsBundle | Should -BeTrue
        $bundle.Architectures | Should -Be 'arm64' -Because 'a resource package has no architecture of its own'
    }

    It 'refuses a file that cannot be read (<Case>)' -ForEach @(
        @{ Case = 'text.msi'; Text = '*not a readable MSI*' }
        @{ Case = 'text.msix'; Text = '*not a zip file*' }
        @{ Case = 'dtd.msix'; Text = '*cannot be read*' }
        @{ Case = 'empty.msix'; Text = '*no manifest*' }
    ) {
        $path = Join-Path $TestDrive "refused\$Case"
        [void][IO.Directory]::CreateDirectory((Split-Path $path -Parent))
        switch ($Case) {
            'dtd.msix' { $null = New-TestMsix -Path $path -Doctype '<!DOCTYPE Package [<!ENTITY x "y">]>' }
            'empty.msix' { $zip = [IO.Compression.ZipFile]::Open($path, 'Create'); [void]$zip.CreateEntry('other.txt'); $zip.Dispose() }
            default { [IO.File]::WriteAllText($path, 'plain text') }
        }
        { Read-IbrInstallerIdentity -Path $path } | Should -Throw $Text
    }

    It 'compares every part of the identity (<Name>)' -ForEach @(
        @{ Name = 'productCode'; Value = '{00000000-0000-0000-0000-000000000001}'; Kind = 'msi' }
        @{ Name = 'productVersion'; Value = '1.2.4'; Kind = 'msi' }
        @{ Name = 'identityName'; Value = 'Contoso.Other'; Kind = 'msix' }
        @{ Name = 'identityPublisherHash'; Value = '8wekyb3d8bbwe'; Kind = 'msix' }
        @{ Name = 'identityVersion'; Value = '1.0.0.1'; Kind = 'msix' }
        @{ Name = 'applicableArchitectures'; Value = 'arm64'; Kind = 'msix' }
        @{ Name = 'isBundle'; Value = $true; Kind = 'msix' }
    ) {
        Set-TestTenant
        $app = ConvertFrom-Json (ConvertTo-Json @(Get-TestApp $Kind)[0] -Depth 5)
        $identity = Read-IbrInstallerIdentity -Path $(if ($Kind -eq 'msi') { $script:MsiFile.FullName } else { $script:MsixFile.FullName })
        Test-IbrInstallerIdentity -Identity $identity -App $app | Should -BeTrue
        $app.$Name = $Value
        Test-IbrInstallerIdentity -Identity $identity -App $app | Should -BeFalse
    }

    It 'compares the upgrade code that Intune returns' {
        Set-TestTenant
        $app = ConvertFrom-Json (ConvertTo-Json @(Get-TestApp 'msi')[0] -Depth 5)
        $identity = Read-IbrInstallerIdentity -Path $script:MsiFile.FullName
        Test-IbrInstallerIdentity -Identity $identity -App $app -Manifest $script:MsiManifest | Should -BeTrue
        $other = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('<MobileMsiData MsiUpgradeCode="{00000000-0000-0000-0000-000000000001}"/>'))
        Test-IbrInstallerIdentity -Identity $identity -App $app -Manifest $other | Should -BeFalse
    }
}

Describe 'Encryption of an original file' {
    It 'gives a content that the key opens, whatever its size (<_>)' -ForEach @(8, 15, 16, 17, 1048576, 1048590) {
        $bytes = [byte[]]::new($_); [Convert]::FromHexString('D0CF11E0A1B11AE1').CopyTo($bytes, 0)
        $sha = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
        $package = Open-IbrInstaller -Stream ([IO.MemoryStream]::new($bytes)) -Kind Msi -Sha256 $sha
        $reader = $package.Content.Open()
        $sent = [byte[]]::new($package.Content.Length); $count = 0
        try { while (($read = $reader.Read($sent, $count, $sent.Length - $count)) -gt 0) { $count += $read } } finally { $reader.Dispose() }
        $count | Should -Be $package.Content.Length
        [Convert]::ToHexString($sent, 0, 32) | Should -Be ([Convert]::ToHexString([Security.Cryptography.HMACSHA256]::HashData($package.Values.MacKey, [byte[]]$sent[32..($count - 1)])))
        $aes = [Security.Cryptography.Aes]::Create(); $aes.Key = $package.Values.EncryptionKey
        $plain = $aes.DecryptCbc([byte[]]$sent[48..($count - 1)], [byte[]]$sent[32..47], [Security.Cryptography.PaddingMode]::PKCS7)
        [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($plain)) | Should -Be $sha
    }

    It 'uses a new key each time and refuses another kind of file' {
        $bytes = [IO.File]::ReadAllBytes($script:MsixFile.FullName); $sha = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
        $keys = @(1..2 | ForEach-Object { [Convert]::ToHexString((Open-IbrInstaller -Stream ([IO.MemoryStream]::new($bytes)) -Kind Msix -Sha256 $sha).Values.EncryptionKey) })
        $keys[0] | Should -Not -Be $keys[1]
        { Open-IbrInstaller -Stream ([IO.MemoryStream]::new($bytes)) -Kind Msi -Sha256 $sha } | Should -Throw '*not an MSI file*'
    }
}

Describe 'Backup of the original files' {
    BeforeAll {
        Set-TestTenant
        $script:First = Invoke-TestBackup 'main'
        $script:Store = Join-Path $TestDrive 'main-store'
        $script:FirstCalls = @($script:Cloud.Calls)
    }

    It 'saves both files, recognized by what they say and not by their name' {
        foreach ($kind in 'msi', 'msix') {
            $entry = Get-TestEntry $script:First $kind
            $file = if ($kind -eq 'msi') { $script:MsiFile } else { $script:MsixFile }
            $entry.status | Should -Be 'Saved' -Because $entry.message
            $entry.match | Should -Be 'Identity'
            $entry.sha256 | Should -Be (Get-FileHash $file.FullName).Hash
            $entry.packageId | Should -Be $entry.sha256.ToLowerInvariant()
            $entry.message | Should -BeLike '*exact size*'
        }
        (Get-TestEntry $script:First 'msi').manifest | Should -Be $script:MsiManifest -Because 'the words of Intune come first'
        @($script:FirstCalls | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
    }

    It 'keeps the exact file, encrypted' {
        $entry = Get-TestEntry $script:First 'msix'
        $path = Join-Path $script:Store "$($script:Tenant)\$($entry.packageFile)"
        [Text.Encoding]::Latin1.GetString([IO.File]::ReadAllBytes($path)).Contains('AppxManifest.xml') | Should -BeFalse
        $open = Open-IbrProtectedFile -Path $path -Protection $script:Protection
        try { [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([IO.Stream]$open.Stream)) | Should -Be (Get-FileHash $script:MsixFile.FullName).Hash } finally { $open.Stream.Dispose() }
        @(Test-IbrPackageLibrary -Entry $script:First.Packages -StoreRoot $script:Store -TenantId $script:Tenant -Protection $script:Protection | ForEach-Object Valid) | Should -Be @($true, $true)
    }

    It 'keeps a file once and does not need the package folder any more' {
        Set-TestTenant
        $again = Invoke-TestBackup 'main' -Source ''
        foreach ($kind in 'msi', 'msix') { (Get-TestEntry $again $kind).message | Should -BeLike 'Already in the library.*'; (Get-TestEntry $again $kind).sha256 | Should -Be (Get-TestEntry $script:First $kind).sha256 }
        @(Get-ChildItem -LiteralPath $script:Store -Recurse -File).Count | Should -Be 2
    }

    It 'does not trust the readable header of a library file' {
        Set-TestTenant
        $store = Join-Path $TestDrive "lying-store\$($script:Tenant)"
        [void][IO.Directory]::CreateDirectory($store)
        $id = (Get-TestEntry $script:First 'msi').packageId
        $stream = [IO.MemoryStream]::new([byte[]]::new($script:MsiFile.Length))
        Protect-IbrFile -InputStream $stream -Protection $script:Protection -DestinationPath (Join-Path $store "$id.ibrpkg") -Metadata @{ packageId = $id; identity = (Read-IbrInstallerIdentity -Path $script:MsiFile.FullName) } -Confirm:$false
        (Get-TestEntry (Invoke-TestBackup 'lying' -Source '') 'msi').status | Should -Be 'Missing'
    }

    It 'says which file to look for when it is not in the folder' {
        Set-TestTenant
        $missing = Invoke-TestBackup 'missing' -Source (Join-Path $script:Folder 'sub')
        (Get-TestEntry $missing 'msix').status | Should -Be 'Saved'
        $entry = Get-TestEntry $missing 'msi'
        $entry.status | Should -Be 'Missing'
        $entry.message | Should -BeLike ('*renamed by the user.msi, version 1.2.3, exactly {0:N0} bytes*' -f $script:MsiFile.Length)
        $missing.Status | Should -Be 'CompletedWithWarnings'
    }

    It 'refuses a file of the same product with another size' {
        $folder = Join-Path $TestDrive 'othersize'
        $null = New-TestMsi -Path (Join-Path $folder 'contoso.msi') -Mark ('B' * 9000)
        Set-TestTenant
        (Get-TestEntry (Invoke-TestBackup 'othersize' -Source $folder) 'msi').status | Should -Be 'Missing'
    }

    It 'never chooses between two different files that both match' {
        $folder = Join-Path $TestDrive 'twins'
        $null = New-TestMsi -Path (Join-Path $folder 'one.msi') -Service
        $null = New-TestMsi -Path (Join-Path $folder 'two.msi') -Service -Mark 'B'
        (Get-Item (Join-Path $folder 'one.msi')).Length | Should -Be $script:MsiFile.Length
        Set-TestTenant
        $entry = Get-TestEntry (Invoke-TestBackup 'twins' -Source $folder) 'msi'
        $entry.status | Should -Be 'NotSaved'
        $entry.message | Should -BeLike '2 different files*Keep only the published one*'
    }

    It 'never prefers the file that names the app to another one with the published name' {
        $folder = Join-Path $TestDrive 'twins'
        $script:Way = 0
        Mock Get-IbrInstallerMatch -ModuleName SmartM365.IntuneBackupRecovery.Packages { $script:Way++; if ($script:Way % 2) { 'Identity' } else { 'Name' } }
        Set-TestTenant
        (Get-TestEntry (Invoke-TestBackup 'mixed' -Source $folder) 'msi').message | Should -BeLike '2 different files*'
    }

    It 'refuses a file changed after it was signed and gives a signer as a fact only when Windows trusts it' {
        Mock Get-AuthenticodeSignature -ModuleName SmartM365.IntuneBackupRecovery.Installers { [pscustomobject]@{ Status = 'HashMismatch'; SignerCertificate = $null } }
        Set-TestTenant
        (Get-TestEntry (Invoke-TestBackup 'changed') 'msi').status | Should -Be 'Missing'
        ($script:LogLines -join "`n") | Should -BeLike '*changed after it was signed*'
        Mock Get-AuthenticodeSignature -ModuleName SmartM365.IntuneBackupRecovery.Installers { $certificate = [pscustomobject]@{}; $certificate | Add-Member -MemberType ScriptMethod -Name GetNameInfo -Value { 'Contoso Signing' }; [pscustomobject]@{ Status = 'UnknownError'; SignerCertificate = $certificate } }
        Set-TestTenant
        $entry = Get-TestEntry (Invoke-TestBackup 'untrusted') 'msi'
        $entry.signature | Should -Be 'NotTrusted'
        $entry.message | Should -BeLike '*does not trust its signature (name given: Contoso Signing)*'
        $entry.message | Should -Not -BeLike '*Signed by*'
        ($script:LogLines -join "`n") | Should -BeLike '*does not trust its signature*'
        Mock Get-AuthenticodeSignature -ModuleName SmartM365.IntuneBackupRecovery.Installers { $certificate = [pscustomobject]@{}; $certificate | Add-Member -MemberType ScriptMethod -Name GetNameInfo -Value { 'Contoso Signing' }; [pscustomobject]@{ Status = 'Valid'; SignerCertificate = $certificate } }
        Set-TestTenant
        $entry = Get-TestEntry (Invoke-TestBackup 'signed') 'msi'
        $entry.signature | Should -Be 'Trusted'
        $entry.message | Should -BeLike '*Signed by Contoso Signing.'
    }

    It 'takes the file of the package folder when the library keeps another one of the same size' {
        $new = New-TestMsi -Path (Join-Path $TestDrive 'republished\renamed by the user.msi') -Service -Mark 'B'
        $new.Length | Should -Be $script:MsiFile.Length
        Set-TestTenant
        [void](Invoke-TestBackup 'republished')
        Set-TestTenant -Msi $new.FullName
        foreach ($run in 1, 2) {
            $entry = Get-TestEntry (Invoke-TestBackup 'republished' -Source (Split-Path $new.FullName -Parent)) 'msi'
            $entry.status | Should -Be 'Saved' -Because $entry.message
            $entry.sha256 | Should -Be (Get-FileHash $new.FullName).Hash -Because "run $run"
            if ($run -eq 1) { $entry.message | Should -BeLike 'Saved from the package folder.*library also keeps another file*' } else { $entry.message | Should -BeLike 'Already in the library.*' }
        }
        (Get-TestEntry (Invoke-TestBackup 'republished' -Source '') 'msi').status | Should -Be 'NotChecked' -Because 'nothing tells which one is published'
    }

    It 'refuses to replace a file of the library by a less certain one (<Case>)' -ForEach @(
        @{ Case = 'name only'; Match = 'Name'; Signature = 'Trusted'; Signer = 'Contoso'; Text = '*recognized by its name only*' }
        @{ Case = 'no signature'; Match = 'Identity'; Signature = 'None'; Signer = ''; Text = '*no trusted signature*' }
        @{ Case = 'another publisher'; Match = 'Identity'; Signature = 'Trusted'; Signer = 'Fabrikam'; Text = '*another publisher signed it (Fabrikam instead of Contoso)*' }
        @{ Case = 'same publisher'; Match = 'Identity'; Signature = 'Trusted'; Signer = 'Contoso'; Text = '' }
    ) {
        InModuleScope SmartM365.IntuneBackupRecovery.Packages -Parameters $_ {
            param($Match, $Signature, $Signer, $Text)
            $file = [pscustomobject]@{ Path = 'C:\new.msi'; Match = $Match; Identity = [pscustomobject]@{ Signature = $Signature; Signer = $Signer } }
            $check = { Assert-IbrInstallerReplacement -File $file -Library @([pscustomobject]@{ Path = 'C:\old.ibrpkg'; Match = 'Identity'; Signature = 'Trusted'; Signer = 'Contoso' }) }
            if ($Text) { $check | Should -Throw $Text } else { $check | Should -Not -Throw }
        }
    }

    It 'compares the file of the package folder with a library file that another password protects' {
        Mock Get-IbrInstallerSigner -ModuleName SmartM365.IntuneBackupRecovery.Packages { [pscustomobject]@{ Status = 'Trusted'; Name = 'Contoso' } }
        Set-TestTenant
        (Get-TestEntry (Invoke-TestBackup 'oldkey') 'msi').status | Should -Be 'Saved'
        $new = New-TestMsi -Path (Join-Path $TestDrive 'oldkey-new\renamed by the user.msi') -Service -Mark 'B'
        Mock Get-IbrInstallerSigner -ModuleName SmartM365.IntuneBackupRecovery.Packages { [pscustomobject]@{ Status = 'None'; Name = '' } }
        $key = New-IbrPasswordProtection -Password (ConvertTo-SecureString 'Another-Test-Password-2026' -AsPlainText -Force)  # secret-scan:allow
        Set-TestTenant -Msi $new.FullName
        $entry = Get-TestEntry (Invoke-TestBackup 'oldkey' -Source (Split-Path $new.FullName -Parent) -Protection $key) 'msi'
        $entry.status | Should -Be 'NotSaved'
        $entry.message | Should -BeLike '*no trusted signature*Nothing was chosen*'
        # The same file is saved again for the new password.
        Set-TestTenant
        (Get-TestEntry (Invoke-TestBackup 'oldkey' -Protection $key) 'msi').status | Should -Be 'Saved'
    }

    It 'does not use the library when the package folder holds two different files' {
        Set-TestTenant
        [void](Invoke-TestBackup 'doubt')
        $entry = Get-TestEntry (Invoke-TestBackup 'doubt' -Source (Join-Path $TestDrive 'twins')) 'msi'
        $entry.status | Should -Be 'NotSaved'
        $entry.message | Should -BeLike '2 different files*Keep only the published one*'
        $entry.sha256 | Should -Be ''
    }

    It 'accepts two copies of the same file' {
        $folder = Join-Path $TestDrive 'copies'
        [void][IO.Directory]::CreateDirectory($folder)
        foreach ($name in 'one.msi', 'two.msi') { Copy-Item -LiteralPath $script:MsiFile.FullName -Destination (Join-Path $folder $name) }
        Set-TestTenant
        (Get-TestEntry (Invoke-TestBackup 'copies' -Source $folder) 'msi').status | Should -Be 'Saved'
    }

    It 'calls an app updated in Intune Outdated' {
        Set-TestTenant
        [void](Invoke-TestBackup 'outdated')
        $new = New-TestMsi -Path (Join-Path $TestDrive 'elsewhere\new.msi') -Version '2.0.0' -Mark ('C' * 5000)
        Set-TestTenant -Msi $new.FullName -Change { param($Msi) $Msi['productVersion'] = '2.0.0' }
        (Get-TestEntry (Invoke-TestBackup 'outdated') 'msi').status | Should -Be 'Outdated'
    }

    It 'does not keep an MSIX app that needs other packages, and says so' {
        Set-TestTenant -Dependency
        $backup = Invoke-TestBackup 'dependency'
        (Get-TestEntry $backup 'msix').status | Should -Be 'NotSupported'
        (Get-TestEntry $backup 'msix').message | Should -BeLike '*1 dependency package*'
        (Get-TestEntry $backup 'msi').status | Should -Be 'Saved'
    }
}

Describe 'Creation of the apps with their original file' {
    BeforeAll {
        Set-TestTenant
        $script:Backup = Invoke-TestBackup 'restore'
        $script:RestoreStore = Join-Path $TestDrive 'restore-store'
    }
    BeforeEach { Reset-TestTarget; $script:Source = Get-TestSource $script:Backup.Path $script:RestoreStore }

    It 'creates, sends and publishes both files, then does nothing the second time' {
        $plan = Get-TestPlan $script:Source
        @($plan.items | ForEach-Object action) | Should -Be @('Create', 'Create') -Because (@($plan.items.reasons) -join ' ')
        @($script:Cloud.Calls | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
        $run = Invoke-TestRun $script:Source $plan
        $run.Status | Should -Be 'Completed' -Because (@($run.Items | ForEach-Object { $_.error; $_.limitations; $_.validation.undocumented }) -join ' ')
        $script:Refused.Count | Should -Be 0
        foreach ($kind in 'msi', 'msix') {
            $type = if ($kind -eq 'msi') { 'windowsMobileMSI' } else { 'windowsUniversalAppX' }
            $app = @(Get-TestApp $kind)[0]
            $app['publishingState'] | Should -Be 'published'
            @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id $app['id'] -Suffix 'assignments').Count | Should -Be 1
            $sent = @($script:Cloud.Files.Values | Where-Object { $_.app -eq $app['id'] })
            $sent.Count | Should -Be 1
            # The simulated Intune accepts a commit only when the key opens the content (size, HMAC, SHA-256).
            $sent[0].isCommitted | Should -BeTrue
            $sent[0].name | Should -Be $(if ($kind -eq 'msi') { 'renamed by the user.msi' } else { 'ContosoTest.msix' })
            $sent[0].size | Should -Be $(if ($kind -eq 'msi') { $script:MsiFile.Length } else { $script:MsixFile.Length })
            $sent[0].manifest | Should -Be (Get-TestEntry $script:Backup $kind).manifest
            @($script:Preview | Where-Object displayName -eq $script:Names[$kind])[0].writes | Should -Contain "POST $($script:Apps)/<new id>/microsoft.graph.$type/contentVersions/<version>/files"
        }
        $body = @($script:Cloud.Bodies | Where-Object { $_['displayName'] -eq $script:Names.msi })[0]
        $body['productCode'] | Should -Be '{5F0C3B2A-6D41-4E8B-9A57-2C1D7E3F9B10}'
        $body['useDeviceContext'] | Should -BeTrue
        foreach ($name in 'committedContentVersion', 'size', 'publishingState', 'id', 'largeIcon') { $body.Contains($name) | Should -BeFalse -Because $name }
        $puts = $script:Cloud.Puts.Count
        $again = Get-TestSource $script:Backup.Path $script:RestoreStore
        @((Get-TestPlan $again 'MissingAndUpdate').items | ForEach-Object action) | Should -Be @('Assign', 'Assign')
        $script:Cloud.Puts.Count | Should -Be $puts
    }

    It 'never sends useDeviceContext (<Value>) for an MSI installed by the system only' -ForEach @(@{ Value = $false }, @{ Value = $true }) {
        $system = (Read-IbrInstallerIdentity -Path $script:MsiFile.FullName).Manifest
        Set-TestTenant -MsiManifest $system -Change { param($Msi) $Msi['useDeviceContext'] = $Value }.GetNewClosure()
        $backup = Invoke-TestBackup "system-$Value"
        Reset-TestTarget
        $source = Get-TestSource $backup.Path (Join-Path $TestDrive "system-$Value-store")
        $run = Invoke-TestRun $source (Get-TestPlan $source)
        $run.Status | Should -Be 'Completed' -Because (@($run.Items | ForEach-Object { $_.error; $_.validation.undocumented }) -join ' ')
        @(Get-TestApp 'msi')[0]['publishingState'] | Should -Be 'published'
        @($script:Cloud.Bodies | Where-Object { $_['displayName'] -eq $script:Names.msi })[0].Contains('useDeviceContext') | Should -BeFalse
    }

    It 'never writes a key or an address to the log, the journal or the plan' {
        $script:Seen = [Collections.Generic.List[string]]::new()
        $inner = Get-IbrGraphTransport
        $script:Inner = $inner
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) if ($Uri -like '*/commit') { $script:Seen.Add([string](ConvertFrom-Json $Body).fileEncryptionInfo.encryptionKey) }; & $script:Inner $Method $Uri $Body }
        $run = Invoke-TestRun $script:Source (Get-TestPlan $script:Source)
        $script:Seen.Count | Should -Be 2
        $text = ($script:LogLines -join "`n") + (Get-ChildItem -LiteralPath $run.RunFolder -Recurse -File | ForEach-Object { [IO.File]::ReadAllText($_.FullName) })
        foreach ($secret in @($script:Seen) + @('FakeSasSignature', 'blob.core', 'encryptionKey')) { $text.Contains($secret) | Should -BeFalse }  # secret-scan:allow
    }

    It 'blocks an app whose file is no longer in the library' {
        $store = Join-Path $TestDrive 'cut-store'
        Copy-Item -LiteralPath $script:RestoreStore -Destination $store -Recurse
        Remove-Item -LiteralPath (Join-Path $store "$($script:Tenant)\$((Get-TestEntry $script:Backup 'msi').packageFile)")
        $plan = Get-TestPlan (Get-TestSource $script:Backup.Path $store)
        $item = @($plan.items | Where-Object displayName -eq $script:Names.msi)[0]
        $item.action | Should -Be 'Blocked'
        ($item.reasons -join ' ') | Should -BeLike '*not in the library*'
        @($plan.items | Where-Object displayName -eq $script:Names.msix)[0].action | Should -Be 'Create'
    }

    It 'finishes the same app after a stop at <Stage>' -ForEach @(
        @{ Stage = 'the third block'; Fail = '' }
        @{ Stage = 'the commit'; Fail = '/commit$' }
        @{ Stage = 'the publication'; Fail = '^PATCH ' }
        @{ Stage = 'the assignments'; Fail = '/assign$' }
    ) {
        $script:Cloud.Fail = $Fail
        if (-not $Fail) { foreach ($value in 201, 201, 400) { $script:Cloud.Answers.Enqueue($value) } }
        $first = Invoke-TestRun $script:Source (Get-TestPlan $script:Source)
        $first.Status | Should -Be 'CompletedWithErrors'
        $script:Cloud.Fail = ''; $script:Cloud.Answers.Clear()
        $source = Get-TestSource $script:Backup.Path $script:RestoreStore
        [void](Get-TestPlan $source)
        $second = Invoke-TestRun $source (Read-IbrJsonFile -Path (Join-Path $first.RunFolder 'plan.json')) -Resume $first.RunFolder
        $second.Status | Should -Be 'Completed' -Because (@($second.Items | ForEach-Object { $_.error; $_.limitations; $_.validation.undocumented }) -join ' ')
        $script:Refused.Count | Should -Be 0
        foreach ($kind in 'msi', 'msix') {
            @(Get-TestApp $kind).Count | Should -Be 1
            @($script:Cloud.Files.Values | Where-Object { $_.app -eq @(Get-TestApp $kind)[0]['id'] }).Count | Should -Be 1
            @(Get-TestApp $kind)[0]['publishingState'] | Should -Be 'published'
        }
    }

    It 'reports an app deleted by hand and goes on with the others in the preview of a resume' {
        $script:Cloud.Fail = '/commit$'
        $first = Invoke-TestRun $script:Source (Get-TestPlan $script:Source)
        $script:Cloud.Fail = ''
        $id = @(Get-TestApp 'msi')[0]['id']
        $script:IbrFakeStore.Collections['beta /deviceAppManagement/mobileApps'].Remove($id)
        $source = Get-TestSource $script:Backup.Path $script:RestoreStore
        [void](Get-TestPlan $source)
        $script:GoneId = $id
        $script:Inner = Get-IbrGraphTransport
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) if ($Uri -like "*/mobileApps/$script:GoneId*") { throw (New-IbrFakeHttpException -StatusCode 404 -Message 'Not found (simulated).') }; & $script:Inner $Method $Uri $Body }
        try { $preview = Get-IbrResumePreview -Plan (Read-IbrJsonFile -Path (Join-Path $first.RunFolder 'plan.json')) -Source $source -Catalog $script:Catalog -Map $script:Map -RunFolder $first.RunFolder -TargetEnvironment Test }
        finally { Set-IbrGraphTransport -Transport $script:Inner }
        $msi = @($preview.Items | Where-Object displayName -eq $script:Names.msi)
        $msi.Count | Should -Be 1
        $msi[0].status | Should -Be 'Error'
        $msi[0].message | Should -BeLike '*cannot be read*'
        @($preview.Items | Where-Object displayName -eq $script:Names.msix)[0].status | Should -Be 'WillWrite'
        @($preview.Writes.Allowed | Where-Object { $_ -like "*$id*" }).Count | Should -Be 0
    }

    It 'never replaces another content on a resume' {
        [void](Invoke-TestRun $script:Source (Get-TestPlan $script:Source))
        $app = @(Get-TestApp 'msi')[0]
        # Another content with the same name and the same size: only its first bytes tell it.
        $file = @($script:Cloud.Files.Values | Where-Object { $_.app -eq $app['id'] })[0]
        $script:Cloud.Blobs[$file.id][0] = $script:Cloud.Blobs[$file.id][0] -bxor 1
        $before = $script:Cloud.Calls.Count
        {
            InModuleScope SmartM365.IntuneBackupRecovery.Packages -Parameters @{ Item = @($script:Source.Items | Where-Object DisplayName -eq $script:Names.msi)[0]; Id = $app['id'] } {
                param($Item, $Id)
                $package = Open-IbrBackupPackage -Entry $Item.Package.Entry -StoreRoot $Item.Package.StoreRoot -TenantId $Item.Package.TenantId -Protection $Item.Package.Protection
                try { Publish-IbrAppContent -AppId $Id -ODataType '#microsoft.graph.windowsMobileMSI' -Package $package -Resume -Confirm:$false } finally { Close-IbrIntuneWin -Package $package }
            }
        } | Should -Throw '*already delivers another content*'
        @($script:Cloud.Calls | Select-Object -Skip $before | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAkXBbEnIhnfbxc
# JHRxrJalcrgpFZQ7EaOTrm44EleTTqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEINghRd0+sJL5S11aP9j0a2iQTcYQj+Hh56XEZBIot30YMA0GCSqG
# SIb3DQEBAQUABIIBgEBVVaKPwwyZ+EjaoBpq/YnRVSr6p+S8yztt2hOjPJtFjzS9
# eX/MboJN4Rx+UHQNyWJHQ17O9Mq02dKGIP3ISIPJnGivlp2r+41LBGeJjsHvyX7u
# Sdmli0+svQIChl9QBcFEUD2fHwvaWhkQpO63/GGBFHzlycDWEVN8izBfaNx1qxxE
# 7Zl5sagP3FgXPEO/dMuCxRUk6iuU9S8A7HpMM9G7iCTNMQS/HM0Gtn2YjmXR7/hW
# gpr2swAtGKuvanB7LJxhIJ6Kk4nvulLVwBoFLCspCBeNuwrtF7mTYfjllDmCFEKL
# r51AGKT3SmIqXiYU4SoNoED61hy9o4eRUuR0kp4LSMsLNWE4TjNfnLnhtzCyzRDK
# ABIedLwLEK2MeP8alRPHD4a6Y65Hb/DTWKn89H3Pm4JAVeYl/9B8QVojMRpTVYTd
# YNMYdd751s/LZJv7IayA5k5f4u4jI6L4niq8SQkcziZ1xL0LYHhdftSo6+gsnU5S
# IZq7RcLuBd1PbVVfaaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNjAw
# MzhaMC8GCSqGSIb3DQEJBDEiBCCN5E+dTtwbcsRiQfs2aOqW7epq9LJBWF8PfmzG
# +EvB+DANBgkqhkiG9w0BAQEFAASCAgBjxs5OmP9ndJOp3vVLVGikY1z0ZscifSGz
# BpFyo9ekoMhCqQhzqgcwZqgMz1Zz+iaSVJxt6V5G7H5IDV3IO0DGT3L+ontRdbFg
# DYm7oXL74K7542td5f2IC6L8MFlO1gZQJC7bdOT6bQHzp1gW54GkU5WtplC25/k3
# ciJQ1SWz9UR0+9Cyms5TB2r+PJ6fdyLyC8b149Act+y5mlGw7GuuDJuDOB6pCW15
# NQPZizUhbJOmllMl8fdEatAtps3GgIq+DUdgtHQoeGbBhWkjJE5r4g+Pi4tpiaKF
# vMTHjSRNiFRR1kJ8zqbC95hdn4Q6dHXqfkcbfBNfSlAuQPwqB1gU8sIqnfGACR9W
# SvWjTv4L+bELe+EXXqnKzJAvcb3o1Qfz9FiDDp0rtWpqRCoOFfKdn1vd7zPYpDJx
# QhH+MG7CSurSvE1hO4c7dBMOnDKRiJ+EcLAlnNGPvGBPZPloetySr1pCdt746TrG
# THzRdLg+x5DXcPiTFMzn8b7fEiHT/OL3NKyDTO13woujZHT9zV3X5PcxkPiFvKOS
# 6JnTelQzf/jOp3dZiqxChjj5OTnENdvp1JU58IHrVOIfzmw4dc/Heh+g87SZ3xuT
# 0TtJUg8IYHwYZunZQ4nLKIy5M9+opJca6ub5WzxbrtuG0Vr/A3SnXcjl+DPSwjCF
# PFklbjtMrg==
# SIG # End signature block
