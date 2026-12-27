#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the macOS, iOS and Android line-of-business apps (PKG, DMG, IPA, APK): identity of the
    original files, backup in the package library, creation of the app from the library and resume. The files
    are fictitious; the simulated Intune publishes them with a key that nobody keeps. No network request.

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
    $script:Protection = New-TestProtection
    $script:Folder = Join-Path $TestDrive 'packages'
    $script:Files = @{
        pkg = New-TestPkg -Path (Join-Path $script:Folder 'renamed.pkg')
        lob = New-TestPkg -Path (Join-Path $script:Folder 'lob.pkg') -BundleId 'com.contoso.lob' -Size 61000 -Component
        dmg = New-TestDmg -Path (Join-Path $script:Folder 'Contoso.dmg')
        ipa = New-TestIpa -Path (Join-Path $script:Folder 'renamed.ipa')
        apk = New-TestApk -Path (Join-Path $script:Folder 'renamed.apk')
    }
    $script:Kinds = @('pkg', 'lob', 'dmg', 'ipa', 'apk')
    $script:Types = @{ pkg = 'macOSPkgApp'; lob = 'macOSLobApp'; dmg = 'macOSDmgApp'; ipa = 'iosLobApp'; apk = 'androidLobApp' }
    $script:Ids = @{}; $script:Names = @{}
    foreach ($index in 0..4) { $script:Ids[$script:Kinds[$index]] = 'a000004{0}-c8d9-4e0f-b1a2-b3c4d5e6f74{0}' -f $index; $script:Names[$script:Kinds[$index]] = 'Contoso {0} app' -f $script:Kinds[$index] }

    function Reset-TestTarget {
        Initialize-IbrFakeWritableGraph -Empty -Groups @(@{ id = 'b2000002-0000-4000-8000-000000000002'; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'contoso-devices-pilot'; securityEnabled = $true; mailEnabled = $false; groupTypes = @('DynamicMembership') })
        Enable-TestContentUpload
    }
    function Get-TestAppBody([string]$Kind) {
        $body = [ordered]@{ '@odata.type' = '#microsoft.graph.' + $script:Types[$Kind]; id = $script:Ids[$Kind]; displayName = $script:Names[$Kind]; description = 'Contoso'; publisher = 'Contoso'; largeIcon = $null; isFeatured = $false; notes = $null; roleScopeTagIds = @('0'); createdDateTime = '2026-11-02T08:15:30Z'; lastModifiedDateTime = '2026-11-02T08:15:30Z'; uploadState = 1; publishingState = 'published'; isAssigned = $true; dependentAppCount = 0; supersedingAppCount = 0; supersededAppCount = 0; committedContentVersion = '1'; size = 1000; fileName = $script:Files[$Kind].Name }
        $more = switch ($Kind) {
            'pkg' { [ordered]@{ primaryBundleId = 'com.contoso.mac'; primaryBundleVersion = '4.2.0'; includedApps = @([ordered]@{ '@odata.type' = '#microsoft.graph.macOSIncludedApp'; bundleId = 'com.contoso.mac'; bundleVersion = '4.2.0' }); ignoreVersionDetection = $false; minimumSupportedOperatingSystem = [ordered]@{ v13_0 = $true }; preInstallScript = $null; postInstallScript = $null } }
            'lob' { [ordered]@{ bundleId = 'com.contoso.lob'; buildNumber = '4200'; versionNumber = '4.2.0'; childApps = @([ordered]@{ '@odata.type' = '#microsoft.graph.macOSLobChildApp'; bundleId = 'com.contoso.lob'; buildNumber = '4200'; versionNumber = '4.2.0' }); md5HashChunkSize = 0; md5Hash = @(); ignoreVersionDetection = $false; installAsManaged = $false; minimumSupportedOperatingSystem = [ordered]@{ v13_0 = $true } } }
            'dmg' { [ordered]@{ primaryBundleId = 'com.contoso.dmg'; primaryBundleVersion = '1.0'; includedApps = @([ordered]@{ '@odata.type' = '#microsoft.graph.macOSIncludedApp'; bundleId = 'com.contoso.dmg'; bundleVersion = '1.0' }); ignoreVersionDetection = $true; minimumSupportedOperatingSystem = [ordered]@{ v13_0 = $true } } }
            'ipa' { [ordered]@{ bundleId = 'com.contoso.ios'; versionNumber = '2.1.0'; buildNumber = '210'; applicableDeviceType = [ordered]@{ iPad = $true; iPhoneAndIPod = $true }; expirationDateTime = '2027-12-01T00:00:00Z'; minimumSupportedOperatingSystem = [ordered]@{ v15_0 = $true } } }
            'apk' { [ordered]@{ packageId = 'com.contoso.android'; versionName = '3.7'; versionCode = '37'; targetedPlatforms = 'androidDeviceAdministrator'; minimumSupportedOperatingSystem = [ordered]@{ v8_0 = $true } } }
        }
        foreach ($name in $more.Keys) { $body[$name] = $more[$name] }
        return $body
    }

    # Tenant with one app of each type, published from the files of the folder.
    function Set-TestTenant([scriptblock]$Change = { }, [hashtable]$File = @{}) {
        Reset-TestTarget
        $store = [ordered]@{}
        foreach ($kind in $script:Kinds) { $body = Get-TestAppBody $kind; & $Change $kind $body; $store[$script:Ids[$kind]] = $body }
        $script:IbrFakeStore.Collections['beta /deviceAppManagement/mobileApps'] = $store
        foreach ($kind in $script:Kinds) {
            $id = $script:Ids[$kind]
            Set-IbrFakeChildList -ItemKey "beta /deviceAppManagement/mobileApps/$id" -Suffix 'assignments' -Values @([ordered]@{ '@odata.type' = '#microsoft.graph.mobileAppAssignment'; id = 'as1'; intent = 'required'; source = 'direct'; settings = $null; target = [ordered]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'b2000002-0000-4000-8000-000000000002' } })
            foreach ($suffix in 'relationships', 'categories') { Set-IbrFakeChildList -ItemKey "beta /deviceAppManagement/mobileApps/$id" -Suffix $suffix -Values @() }
            Publish-TestInstaller -AppId $id -Path $(if ($File[$kind]) { $File[$kind] } else { $script:Files[$kind].FullName })
        }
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

Describe 'Identity of a macOS, iOS or Android file' {
    It 'reads an IPA whose Info.plist is <Form>' -ForEach @(@{ Form = 'binary'; Xml = $false }, @{ Form = 'XML'; Xml = $true }) {
        $title = 'Contoso ' + [char]0xE9 + ' <1> & a long name'
        $identity = Read-IbrInstallerIdentity -Path (New-TestIpa -Path (Join-Path $TestDrive "read\$Form.ipa") -Xml:$Xml -Title $title).FullName
        @($identity.Kind, $identity.Name, $identity.Version, $identity.Build) | Should -Be @('Ipa', 'com.contoso.ios', '2.1.0', '210')
        $manifest = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($identity.Manifest))
        $manifest | Should -BeLike '*{UrlPlaceHolder}*'
        $manifest.Contains('<key>title</key><string>' + [Security.SecurityElement]::Escape($title) + '</string>') | Should -BeTrue
        $manifest.Contains('<key>MinimumOSVersion</key><string>15.0</string>') | Should -BeTrue
    }

    It 'reads a binary list written by another program' {
        # Written by the plistlib module of Python: more than 15 keys, long texts, accents, lists and an inner dictionary.
        $zlib = [IO.Compression.ZLibStream]::new([IO.MemoryStream]::new([Convert]::FromBase64String('eNp1kc1PE0EYh993VvlQgeWjoIiI4geiLjst0BZRFAgJAQRZQAWhqWWETba7tbvg23jUswf/A/kXPJh4MybGizF68Ga8kBhiPEhMjNGDI0MVpM5m5nnnN5NnMjs3M47tB6b5QW9Cpu3aXVRcUrpn776y8gq9sqq6JlRbt/9A/cGGQ42Hm44cPXb8xMmWU62nz5w12kwejrR3dEZj8a5z3ecv9Fy8lNCr+wZ6l9x5R/TbfsZJ5i4n02I2nw2mPNdP6FV/5vPCDexbtsgm9Pp8aC162WBKZH3bc60ga7sLCb0iv7iZTw2JnGmaClwhrBBRaFfoUOhUiCrEFOIb4MrClYUrC1cWrixcWbiycGXhysKVJawsYWUJK0s4Iu86bI2L20t2VviDY4ueK0athK6P2K6dXkqPWpv3mZsc7BfLdkoMJNO2k/P0OugDD1wI5OjL3gRrsl6TTEJGfg7YkJJ1ICn3vdGaZ+5kPXfBcMSycOSxKS9tyL8deL5nZHKBPHkybsSMqBWPRceu0DiRRUQTstPk74GmNka6qkDXNknX8wVN/6lo5m9JN7bUNLt1QnPbZiTfkf5NdNoRVdLOrIoKhNVUKK2hgnGICue19J+FusILVDrBOw1zpbdPR51BCQzJZ/DgPjyCx/AUnsFLeA3v4D2swidYh+8IWIzlGMIGbMZW5BjDHhzAEZzAGczgPXyIz/EFvsWP+Bm/4Dp+xW/4gwErYmUsxBpZC4uwHjbMppnN7rIHbIU9Ya/YKvuphbQ2zdQ6tJjWBRuNoSL0w7amdf8CiZVA1g==')), [IO.Compression.CompressionMode]::Decompress)
        $out = [IO.MemoryStream]::new(); $zlib.CopyTo($out); $zlib.Dispose()
        $values = InModuleScope SmartM365.IntuneBackupRecovery.Installers -Parameters @{ Bytes = $out.ToArray() } { param($Bytes) Read-IbrPropertyList -Bytes $Bytes }
        $values['CFBundleIdentifier'] | Should -Be 'com.contoso.python'
        $values['CFBundleVersion'] | Should -Be '987'
        $values['CFBundleDisplayName'] | Should -Be ('Contoso {0}t{0} application' -f [char]0xE9)
        $values['Key023'] | Should -Be ('x' * 23)
    }

    It 'reads an APK (<Case>)' -ForEach @(@{ Case = 'UTF-8'; Option = @{} }, @{ Case = 'UTF-16'; Option = @{ Utf16 = $true } }, @{ Case = 'without the names'; Option = @{ NoNames = $true } }) {
        $identity = Read-IbrInstallerIdentity -Path (New-TestApk -Path (Join-Path $TestDrive "read\$Case.apk") @Option).FullName
        @($identity.Kind, $identity.Name, $identity.Version, $identity.Build) | Should -Be @('Apk', 'com.contoso.android', '3.7', '37')
        $xml = [xml][Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($identity.Manifest))
        $xml.AndroidManifestProperties.Package | Should -Be 'com.contoso.android'
        $xml.AndroidManifestProperties.PackageVersionCode | Should -Be '37'
        $xml.AndroidManifestProperties.MinSdkVersion | Should -Be '26'
    }

    It 'reads a PKG (<Case>)' -ForEach @(@{ Case = 'distribution'; Option = @{} }, @{ Case = 'component'; Option = @{ Component = $true } }, @{ Case = 'not compressed'; Option = @{ Plain = $true } }) {
        $identity = Read-IbrInstallerIdentity -Path (New-TestPkg -Path (Join-Path $TestDrive "read\$Case.pkg") @Option).FullName
        $identity.Kind | Should -Be 'Pkg'
        foreach ($pair in 'com.contoso.mac|4.2.0', 'com.contoso.mac|4200', 'com.contoso.mac.pkg|4.2.0') { $identity.Packages | Should -Contain $pair }
    }

    It 'refuses a damaged file (<Case>)' -ForEach @(
        @{ Case = 'text.ipa'; Text = '*not a zip file*' }, @{ Case = 'text.apk'; Text = '*not a zip file*' }, @{ Case = 'text.pkg'; Text = '*not a PKG file*' }, @{ Case = 'text.dmg'; Text = '*not a DMG file*' }
        @{ Case = 'list.ipa'; Text = '*Info.plist*cannot be read*' }, @{ Case = 'manifest.apk'; Text = '*manifest*cannot be read*' }, @{ Case = 'cut.pkg'; Text = '*cannot be read*' }, @{ Case = 'none.ipa'; Text = '*no Info.plist*' }
    ) {
        $path = Join-Path $TestDrive "refused\$Case"
        [void][IO.Directory]::CreateDirectory((Split-Path $path -Parent))
        switch ($Case) {
            'list.ipa' { $null = New-TestZip $path ([ordered]@{ 'Payload/A.app/Info.plist' = [byte[]]([Text.Encoding]::ASCII.GetBytes('bplist00') + [byte[]]::new(20) + [byte[]](1..40 | ForEach-Object { 255 })) }) }
            'none.ipa' { $null = New-TestZip $path ([ordered]@{ 'other.txt' = [byte[]]@(1) }) }
            'manifest.apk' { $null = New-TestZip $path ([ordered]@{ 'AndroidManifest.xml' = [byte[]](3, 0, 8, 0, 99, 0, 0, 0, 1, 0, 28, 0, 255, 255, 255, 127, 1, 1, 1, 1, 1, 1, 1, 1) }) }
            'cut.pkg' { [IO.File]::WriteAllBytes($path, [byte[]][IO.File]::ReadAllBytes($script:Files.pkg.FullName)[0..60]) }
            default { [IO.File]::WriteAllText($path, 'plain text ' * 100) }
        }
        { Read-IbrInstallerIdentity -Path $path } | Should -Throw $Text
    }

    It 'compares the identity (<Kind>, <Name>)' -ForEach @(
        @{ Kind = 'ipa'; Name = 'bundleId'; Value = 'com.contoso.other' }, @{ Kind = 'ipa'; Name = 'versionNumber'; Value = '2.1.1' }, @{ Kind = 'ipa'; Name = 'buildNumber'; Value = '211' }
        @{ Kind = 'apk'; Name = 'packageId'; Value = 'com.contoso.other' }, @{ Kind = 'apk'; Name = 'versionCode'; Value = '38' }, @{ Kind = 'apk'; Name = 'versionName'; Value = '3.8' }
    ) {
        $app = ConvertFrom-Json (ConvertTo-Json (Get-TestAppBody $Kind) -Depth 5)
        $identity = Read-IbrInstallerIdentity -Path $script:Files[$Kind].FullName
        Test-IbrInstallerIdentity -Identity $identity -App $app | Should -BeTrue
        $app.$Name = $Value
        Test-IbrInstallerIdentity -Identity $identity -App $app | Should -BeFalse
    }

    It 'never recognizes an iOS app without any version' {
        $app = ConvertFrom-Json (ConvertTo-Json (Get-TestAppBody 'ipa') -Depth 5)
        $app.versionNumber = ''; $app.buildNumber = $null
        Test-IbrInstallerIdentity -Identity (Read-IbrInstallerIdentity -Path $script:Files.ipa.FullName) -App $app | Should -BeFalse
    }

    It 'does not take the version of the installer for the version of the app (<Case>)' -ForEach @(
        @{ Case = 'pkg-ref'; Content = '<installer-gui-script><pkg-ref id="com.contoso.mac" version="0"/></installer-gui-script>' }
        @{ Case = 'pkg-info'; Content = '<pkg-info identifier="com.contoso.mac" version="1"/>' }
        @{ Case = 'product'; Content = '<installer-gui-script><product id="com.contoso.mac" version="7.7"/></installer-gui-script>' }
    ) {
        $app = ConvertFrom-Json (ConvertTo-Json (Get-TestAppBody 'pkg') -Depth 5)
        $identity = Read-IbrInstallerIdentity -Path (New-TestPkg -Path (Join-Path $TestDrive "installer\$Case\genuine.pkg") -Content $Content).FullName
        Get-IbrInstallerMatch -Identity $identity -App $app -FileName @('genuine.pkg') | Should -Be 'Name'
        Get-IbrInstallerMatch -Identity $identity -App $app -FileName @('other.pkg') | Should -Be ''
        # The version of the app itself still refuses the file, and so does a library header without the list of the apps.
        $bundle = Read-IbrInstallerIdentity -Path (New-TestPkg -Path (Join-Path $TestDrive "installer\$Case\bundle.pkg") -Content '<installer-gui-script><pkg-ref id="com.contoso.mac" version="0"><bundle-version><bundle id="com.contoso.mac" CFBundleShortVersionString="4.1.0"/></bundle-version></pkg-ref></installer-gui-script>').FullName
        Get-IbrInstallerMatch -Identity $bundle -App $app -FileName @('bundle.pkg') | Should -Be ''
        $identity.PSObject.Properties.Remove('Apps')
        Get-IbrInstallerMatch -Identity $identity -App $app -FileName @('genuine.pkg') | Should -Be ''
    }

    It 'accepts the name of a PKG only when the file does not name the app' {
        $identity = Read-IbrInstallerIdentity -Path $script:Files.pkg.FullName
        $app = ConvertFrom-Json (ConvertTo-Json (Get-TestAppBody 'pkg') -Depth 5)
        Get-IbrInstallerMatch -Identity $identity -App $app -FileName @('other.pkg') | Should -Be 'Identity'
        $app.primaryBundleVersion = '5.0'; $app.includedApps[0].bundleVersion = '5.0'
        Get-IbrInstallerMatch -Identity $identity -App $app -FileName @('renamed.pkg') | Should -Be '' -Because 'this app is in the file with another version'
        $app.primaryBundleVersion = '9.9'
        Get-IbrInstallerMatch -Identity $identity -App $app -FileName @('renamed.pkg') | Should -Be '' -Because 'one app with another version is enough to refuse the file'
        $app = ConvertFrom-Json (ConvertTo-Json (Get-TestAppBody 'pkg') -Depth 5)
        $app.primaryBundleId = 'typed.by.hand'
        Get-IbrInstallerMatch -Identity $identity -App $app -FileName @('renamed.pkg') | Should -Be 'Name' -Because 'the main app is not in the file, though another one is'
        Get-IbrInstallerMatch -Identity $identity -App $app -FileName @('other.pkg') | Should -Be ''
        $app.includedApps[0].bundleId = 'typed.by.hand'
        Get-IbrInstallerMatch -Identity $identity -App $app -FileName @('renamed.pkg') | Should -Be 'Name'
        Get-IbrInstallerMatch -Identity $identity -App $app -FileName @('other.pkg', '') | Should -Be ''
    }
}

Describe 'What Intune adds to or refuses for these apps' {
    It 'accepts the systems Intune lists as not required, but not another requirement' {
        InModuleScope SmartM365.IntuneBackupRecovery.Restore -Parameters @{ type = @($script:Catalog.types | Where-Object key -EQ 'AppWithContent')[0] } {
            param($type)
            $expected = '{"@odata.type":"#microsoft.graph.iosLobApp","displayName":"A","minimumSupportedOperatingSystem":{"v15_0":true,"v16_0":false}}' | ConvertFrom-Json
            $actual = '{"@odata.type":"#microsoft.graph.iosLobApp","displayName":"A","minimumSupportedOperatingSystem":{"v15_0":true,"v16_0":false,"v27_0":false}}' | ConvertFrom-Json
            @(Get-IbrRestoreDifference -Type $type -ExpectedObject $expected -ActualObject $actual).Count | Should -Be 0
            $actual.minimumSupportedOperatingSystem.v27_0 = $true
            @(Get-IbrRestoreDifference -Type $type -ExpectedObject $expected -ActualObject $actual).path | Should -Be 'minimumSupportedOperatingSystem.v27_0'
            $actual.minimumSupportedOperatingSystem.v27_0 = $false; $actual.minimumSupportedOperatingSystem.v15_0 = $false
            @(Get-IbrRestoreDifference -Type $type -ExpectedObject $expected -ActualObject $actual).path | Should -Be 'minimumSupportedOperatingSystem.v15_0'
        }
    }

    It 'does not send the removal setting of a macOS app that is not installed as managed' {
        InModuleScope SmartM365.IntuneBackupRecovery.Restore {
            $app = '{"@odata.type":"#microsoft.graph.macOSLobApp","installAsManaged":false}' | ConvertFrom-Json
            $assignment = '{"intent":"required","target":{"@odata.type":"#microsoft.graph.allDevicesAssignmentTarget"},"settings":{"@odata.type":"#microsoft.graph.macOsLobAppAssignmentSettings","uninstallOnDeviceRemoval":false}}' | ConvertFrom-Json
            $map = [pscustomobject]@{ entries = @() }
            $sent = @(Get-IbrMappedAssignment -Assignment @($assignment) -Map $map -Limitations ([Collections.Generic.List[string]]::new()) -App $app)[0]
            $sent.settings.PSObject.Properties['uninstallOnDeviceRemoval'] | Should -BeNullOrEmpty
            $sent.settings.'@odata.type' | Should -Be '#microsoft.graph.macOsLobAppAssignmentSettings'
            $assignment.settings.uninstallOnDeviceRemoval | Should -BeFalse -Because 'the backup itself does not change'
            $app.installAsManaged = $true
            @(Get-IbrMappedAssignment -Assignment @($assignment) -Map $map -Limitations ([Collections.Generic.List[string]]::new()) -App $app)[0].settings.uninstallOnDeviceRemoval | Should -BeFalse
            $app.installAsManaged = $false; $assignment.settings.uninstallOnDeviceRemoval = $true
            @(Get-IbrMappedAssignment -Assignment @($assignment) -Map $map -Limitations ([Collections.Generic.List[string]]::new()) -App $app)[0].settings.uninstallOnDeviceRemoval | Should -BeTrue -Because 'a real choice is never dropped silently'
        }
    }
}

Describe 'Backup and creation of the macOS, iOS and Android apps' {
    BeforeAll {
        Set-TestTenant
        $script:Backup = Invoke-TestBackup 'main'
        $script:Store = Join-Path $TestDrive 'main-store'
    }

    It 'saves the five files and says how each one was recognized' {
        foreach ($kind in $script:Kinds) {
            $entry = Get-TestEntry $script:Backup $kind
            $entry.status | Should -Be 'Saved' -Because "$kind $($entry.message)"
            $entry.match | Should -Be $(if ($kind -eq 'dmg') { 'Name' } else { 'Identity' })
            $entry.sha256 | Should -Be (Get-FileHash $script:Files[$kind].FullName).Hash
        }
        (Get-TestEntry $script:Backup 'dmg').message | Should -BeLike '*name and its exact size only*'
        ($script:LogLines -join "`n") | Should -BeLike '*Contoso dmg app: *name and its exact size only*'
        @(Test-IbrPackageLibrary -Entry $script:Backup.Packages -StoreRoot $script:Store -TenantId $script:Tenant -Protection $script:Protection | Where-Object { -not $_.Valid }).Count | Should -Be 0
    }

    It 'finds the five files again in the library alone' {
        Set-TestTenant
        $again = Invoke-TestBackup 'main' -Source ''
        foreach ($kind in $script:Kinds) { (Get-TestEntry $again $kind).message | Should -BeLike 'Already in the library.*'; (Get-TestEntry $again $kind).match | Should -Be (Get-TestEntry $script:Backup $kind).match }
        @(Get-ChildItem -LiteralPath $script:Store -Recurse -File).Count | Should -Be 5
    }

    It 'does not accept a DMG with another name, nor choose between two' {
        $folder = Join-Path $TestDrive 'dmg'
        $null = New-TestDmg -Path (Join-Path $folder 'Other.dmg')
        Set-TestTenant
        $entry = Get-TestEntry (Invoke-TestBackup 'dmg' -Source $folder) 'dmg'
        $entry.status | Should -Be 'Missing'
        $entry.message | Should -BeLike '*Contoso.dmg, version 1.0, exactly*'
        foreach ($name in 'a', 'b') { $null = New-TestDmg -Path (Join-Path $folder "$name\Contoso.dmg") }
        (Get-TestEntry (Invoke-TestBackup 'dmg' -Source $folder) 'dmg').message | Should -BeLike '2 different files match*'
    }

    It 'never chooses between two files of the library' {
        # Two published DMG with the same name and the same size, one after the other.
        $other = New-TestDmg -Path (Join-Path $TestDrive 'second\Contoso.dmg')
        Copy-Item -LiteralPath $script:Store -Destination (Join-Path $TestDrive 'twice-store') -Recurse
        $folder = Join-Path $TestDrive "twice-store\$($script:Tenant)"
        $sha = (Get-FileHash $other.FullName).Hash.ToLowerInvariant()
        $stream = [IO.File]::OpenRead($other.FullName)
        try { Protect-IbrFile -InputStream $stream -Protection $script:Protection -DestinationPath (Join-Path $folder "$sha.ibrpkg") -Metadata @{ packageId = $sha; identity = (Read-IbrInstallerIdentity -Path $other.FullName) } -Confirm:$false } finally { $stream.Dispose() }
        Set-TestTenant
        $entry = Get-TestEntry (Invoke-TestBackup 'twice' -Source '') 'dmg'
        $entry.status | Should -Be 'NotChecked'
        $entry.message | Should -BeLike '2 different files of the library match*put it in the package folder*' -Because 'the library was read: the message starts with the cause'
    }

    It 'says what is known of the signature, and when the backup does not say it' {
        Reset-TestTarget
        $source = Get-TestSource $script:Backup.Path $script:Store
        foreach ($item in (Get-TestPlan $source).items) { ($item.reasons -join ' ') | Should -BeLike '*signature of the package is not checked*' -Because $item.displayName }
        foreach ($entry in $source.Integrity.Packages) { $entry.PSObject.Properties.Remove('signature') }
        $items = @((Get-TestPlan $source).items)
        $items.Count | Should -Be 5
        foreach ($item in $items) { ($item.reasons -join ' ') | Should -BeLike '*backup does not say if the signature*' -Because $item.displayName }
    }

    It 'creates, sends and publishes the five files' {
        Reset-TestTarget
        $source = Get-TestSource $script:Backup.Path $script:Store
        $plan = Get-TestPlan $source
        @($plan.items | ForEach-Object action) | Should -Be @(1..5 | ForEach-Object { 'Create' }) -Because (@($plan.items.reasons) -join ' ')
        (@($plan.items | Where-Object displayName -eq $script:Names.dmg)[0].reasons -join ' ') | Should -BeLike '*file name and its exact size only*'
        @($plan.items | Where-Object { ($_.reasons -join ' ') -like '*exact size only*' }).Count | Should -Be 1
        $run = Invoke-TestRun $source $plan
        $run.Status | Should -Be 'Completed' -Because (@($run.Items | ForEach-Object { $_.error; $_.limitations; $_.validation.undocumented }) -join ' ')
        $script:Refused.Count | Should -Be 0
        foreach ($kind in $script:Kinds) {
            $app = @(Get-TestApp $kind)[0]
            $app['@odata.type'] | Should -Be ('#microsoft.graph.' + $script:Types[$kind])
            $app['publishingState'] | Should -Be 'published'
            $sent = @($script:Cloud.Files.Values | Where-Object { $_.app -eq $app['id'] })
            $sent.Count | Should -Be 1
            $sent[0].isCommitted | Should -BeTrue
            $sent[0].size | Should -Be $script:Files[$kind].Length
            $sent[0].manifest | Should -Not -BeNullOrEmpty -Because 'sent for iOS and Android, written by Intune for macOS'
            $body = @($script:Cloud.Bodies | Where-Object { $_['displayName'] -eq $script:Names[$kind] })[0]
            foreach ($name in (Get-TestAppBody $kind).Keys | Where-Object { $_ -in 'primaryBundleId', 'includedApps', 'bundleId', 'childApps', 'packageId', 'versionCode', 'versionNumber', 'minimumSupportedOperatingSystem', 'applicableDeviceType', 'targetedPlatforms' }) { $body.Contains($name) | Should -BeTrue -Because "$kind $name" }
        }
    }

    It 'finishes the same apps after a stop at <Stage>, with the proof kept in the journal' -ForEach @(@{ Stage = 'the commit'; Fail = '/commit$' }, @{ Stage = 'the publication'; Fail = '^PATCH ' }, @{ Stage = 'the assignments'; Fail = '/assign$' }) {
        Reset-TestTarget
        $source = Get-TestSource $script:Backup.Path $script:Store
        $script:Cloud.Fail = $Fail
        $first = Invoke-TestRun $source (Get-TestPlan $source)
        $first.Status | Should -Be 'CompletedWithErrors'
        $script:Cloud.Fail = ''
        $puts = $script:Cloud.Puts.Count
        $source = Get-TestSource $script:Backup.Path $script:Store
        [void](Get-TestPlan $source)
        $second = Invoke-TestRun $source (Read-IbrJsonFile -Path (Join-Path $first.RunFolder 'plan.json')) -Resume $first.RunFolder
        $second.Status | Should -Be 'Completed' -Because (@($second.Items | ForEach-Object { $_.error; $_.validation.undocumented }) -join ' ')
        foreach ($kind in $script:Kinds) { @(Get-TestApp $kind).Count | Should -Be 1; @(Get-TestApp $kind)[0]['publishingState'] | Should -Be 'published' }
        ($script:Cloud.Puts.Count -eq $puts) | Should -Be ($Stage -ne 'the commit') -Because 'a content that Intune holds completely is not sent again'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCWThQvTiWrm6Ef
# C7cj1tb5Nmo5hXR92ZsZM/mFJruj0aCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIPDARflnjS4R1NM4AgfNZ17bfcKwjKF8DMObeD0Oul5iMA0GCSqG
# SIb3DQEBAQUABIIBgGFAYYUcvDBTljqy6kSUhZZ5ORGDZq/qAt7DG8a1f9EPPOqj
# nGhq2j8IGuL1FsFsmtYSg5KX8ugMtV7G0KKlpT66H3rvlZfil962xxAWxtpDSeNV
# NhJup74kRXvtDDhxGIepHhu9gqXg8i41Mnlc2r7rzftOMfH+CiZXfmkcx69Hc+RU
# BJn0vMQv/9kD7pWGgDiGtTDtWTm7MEw5y1NUj/tnuxrPK3749twADZZh95K7eMpu
# wESDnn4N+EDt5Wic0UX2FozBKr5y7EQxrQFQjp2UJ3FdrJd//1LES7jb6W+a1dLS
# af6ON56yiV9EJgXOacBW+abiJqepbt1bE/35MHd1lsTOnUzCcSxDScX6Q86dz1AL
# txnDkmgCpTsMluMvD2XaxQkzFzoGRY86naT9kJLzEwUGrg3nlv6HBIqDFAC03asg
# E/PVJ3TG7d5jeLGLQ0gcdwa0jfeiBvtjoqrmyaca3y3dstNM7sujZOg4g7vCgqwi
# UJDmuzrBZj8eNNdkL6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTU1
# MjhaMC8GCSqGSIb3DQEJBDEiBCAZzHJBcEtB27g8v9u5xSjnRUI+7Q8/ViMKiD0v
# D660pDANBgkqhkiG9w0BAQEFAASCAgAvsCZOUyoji5wppvz/Nn+65n7jJBHEkjpF
# HKJvIhN7ngIJD82uF4hRKWoO/1UwrQ+wcEBenkO3cBhmhysj3HlDm3EBX1Mfv7sn
# PxjxILa+iIhS872FZfPraSFdVYegiaZbcL1uIX/lrd2mzZXNptxVUBrGTJRJjOkN
# 92AHQXuXAIBCuCD6vFWWoX8uWs76O6eVM8jYpkEV48NwOOU4DfEvtp0vIfPPBErO
# j1hIZA6K4wjltaRaSHJbwugaI7E8XfG0xwdvgDZLIMvo+tYu1B4NTHVUUzKtVA2C
# yrvwiughBZAGZcO11BCtHEusG/djBAZv6zD5n96pdo7nEiUxchkb4AB0RFg8bGCX
# 4YZEIe1ibDCJYR6Qxu2VyYAtYM27MZmA3hkgyF4QNTFGVHlD936a59iUo4b4tYG3
# f2yPlFptWGBBWOVQGNVKU1OAPy3Mu3Rlyf3j80HUZhS189JwB2TXdSiUJwDNvUGz
# qmqbf6teYRVuh+CSi37BiZimkSH1Wjx5u7IK2QZK5yC/qKLmUCi0RQkJrZvegQSG
# SZ0gmXrfGBmxDo+wXKCd6VmqKQZ/mtjM7tcehYYRzQwF/P0+J+2kyIuyZi9bWW/9
# q3YpCRlM7ozmyEUKWdk5U60B92v7mI6XfXpxKlN/HCIVcCpyqN+mSp5IbEjuMz2H
# JgUAlaoCmQ==
# SIG # End signature block
