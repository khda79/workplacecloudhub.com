#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the application (certificate) sign-in that may write in a live validation
    campaign: profile opt-in, protected tenants, read-only lock, tenant and application checked
    before every write, campaign bounds, separate evidence. The sign-in is mocked; no network
    request is sent. All ids are fictitious.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Core', 'Catalog', 'Graph', 'Adapters\Adapters', 'Backup', 'Validate', 'Mapping', 'Restore')) {
        $relative = if ($module -like 'Adapters\*') { 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1' } else { 'Modules\SmartM365.IntuneBackupRecovery.{0}.psm1' -f $module }
        Import-Module (Join-Path $script:AppRoot $relative) -Force
    }
    Import-Module (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveValidation.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveCampaign.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Target = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:Production = '5d0c7be1-93a4-4c2f-8b16-2e7f4a6d9c08'
    $script:App = '7c2e9b14-5a3d-4f8e-b6c1-0d9a8e7f6b53'
    $script:OtherId = '11111111-2222-4333-8444-555555555555'
    $script:Path = '/beta/deviceAppManagement/mobileAppCategories'
    $script:Key = 'AppCategory|a1b2c3d4-0011-4000-8000-1b7e57000101'

    function New-AppConfig([hashtable]$App = @{}, [hashtable]$Prod = @{}, [hashtable]$More = @{}) {
        $values = [ordered]@{ TenantId = $script:Target; AuthMode = 'Certificate'; ClientId = $script:App; CertificateThumbprint = ('AB' * 20); Environment = 'Test'; Usage = 'BackupAndRestore'; AllowCertificateWrite = $true; RequireEncryption = $false }
        foreach ($name in $App.Keys) { $values[$name] = $App[$name] }
        $protected = [ordered]@{ TenantId = $script:Production; AuthMode = 'Certificate'; ClientId = $script:OtherId; CertificateThumbprint = ('CD' * 20); Environment = 'Production'; Usage = 'BackupOnly' }
        foreach ($name in $Prod.Keys) { $protected[$name] = $Prod[$name] }
        $tenants = [ordered]@{ app = $values; prod = $protected }
        foreach ($name in $More.Keys) { $tenants[$name] = $More[$name] }
        $document = [ordered]@{
            Tenants = $tenants
            Graph   = [ordered]@{ BaseUri = 'https://graph.microsoft.com/beta'; V1BaseUri = 'https://graph.microsoft.com/v1.0'; MaxRetries = 1 }
            Paths   = [ordered]@{ LogDirectory = (Join-Path $TestDrive 'Logs'); BackupRoot = (Join-Path $TestDrive 'Backups'); RunRoot = (Join-Path $TestDrive 'data\runs') }
        }
        return (ConvertTo-Json $document -Depth 6 | ConvertFrom-Json)
    }
    function Get-Refusal([psobject]$Config, [string]$ConfirmTenant = $script:Target, [string]$Tenant = 'app') {
        Test-IbrApplicationWriteAllowed -TenantProfile (Get-IbrTenantProfile -Config $Config -Tenant $Tenant) -Config $Config -ConfirmTenant $ConfirmTenant
    }
    function Set-SignedIn([string]$TenantId = $script:Target, [string]$ClientId = $script:App, [string]$AuthType = 'AppOnly') {
        $script:Context = [pscustomobject]@{ TenantId = $TenantId; Account = $null; ClientId = $ClientId; AuthType = $AuthType; Scopes = @('DeviceManagementApps.Read.All', 'DeviceManagementApps.ReadWrite.All', 'DeviceManagementConfiguration.Read.All', 'DeviceManagementRBAC.Read.All', 'Group.Read.All') }
    }
    function Initialize-SignInMock {
        $graph = 'SmartM365.IntuneBackupRecovery.Graph'
        Mock -ModuleName $graph Assert-IbrGraphModule { }
        Mock -ModuleName $graph Disconnect-MgGraph { }
        Mock -ModuleName $graph Test-IbrAuthCertificate { [pscustomobject]@{ Status = 'Valid' } }
        Mock -ModuleName $graph Connect-MgGraph { }
        Mock -ModuleName $graph Get-MgContext { $script:Context }
        Mock Get-MgContext { $script:Context }
    }
    function Connect-App([psobject]$Config = (New-AppConfig), [string]$Tenant = 'app', [string]$WriteTenant = $script:Target) {
        $arguments = @{ TenantProfile = (Get-IbrTenantProfile -Config $Config -Tenant $Tenant); Scopes = @('DeviceManagementApps.Read.All') }
        if ($WriteTenant) { $arguments.ApplicationWriteTenant = $WriteTenant; $arguments.ApplicationWriteConfig = $Config }
        Connect-IbrGraph @arguments
    }
    function Get-WriteText { @($script:IbrFakeStore.Writes | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) }
}

AfterAll {
    Set-IbrGraphTransport -Transport $null
    Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false
    Set-IbrLogPath -Path ''
    Clear-IbrFakeGraph
}

Describe 'Interactive sign-in of a profile that has an app registration' {
    BeforeEach { Initialize-SignInMock; $script:Context = [pscustomobject]@{ TenantId = $script:Target; Account = 'admin@contoso.example'; ClientId = $script:OtherId; AuthType = 'Delegated'; Scopes = @('DeviceManagementApps.Read.All') } }

    It 'sends neither the application id nor the certificate' {
        $connection = Connect-IbrGraph -TenantProfile (ConvertTo-IbrInteractiveProfile -TenantProfile (Get-IbrTenantProfile -Config (New-AppConfig) -Tenant 'app')) -Scopes @('DeviceManagementApps.Read.All')
        $connection.AuthType | Should -Be 'Delegated'
        $connection.Identity | Should -Be 'admin@contoso.example'
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Graph Connect-MgGraph -Times 1 -Exactly -ParameterFilter { -not $ClientId -and -not $CertificateThumbprint -and $TenantId -eq $script:Target -and 'DeviceManagementApps.Read.All' -in $Scopes }
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Graph Test-IbrAuthCertificate -Times 0 -Exactly
        Get-IbrGraphSessionMode | Should -Be 'ReadWrite'
    }

    It 'keeps a BackupOnly tenant read only and never asks for write permissions' {
        $script:Context.TenantId = $script:Production
        $interactive = ConvertTo-IbrInteractiveProfile -TenantProfile (Get-IbrTenantProfile -Config (New-AppConfig) -Tenant 'prod')
        { Connect-IbrGraph -TenantProfile $interactive -Scopes @('DeviceManagementApps.ReadWrite.All') } | Should -Throw '*write permissions are never requested*'
        [void](Connect-IbrGraph -TenantProfile $interactive -Scopes @('DeviceManagementApps.Read.All'))
        Get-IbrGraphSessionMode | Should -Be 'ReadOnly'
        { Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false } | Should -Throw
    }

    It 'refuses the account of another tenant' {
        $script:Context.TenantId = $script:Production
        { Connect-IbrGraph -TenantProfile (ConvertTo-IbrInteractiveProfile -TenantProfile (Get-IbrTenantProfile -Config (New-AppConfig) -Tenant 'app')) -Scopes @('DeviceManagementApps.Read.All') } | Should -Throw '*does not match the tenant profile*'
    }
}

Describe 'Application write: tenant profile' {
    It 'accepts the opted-in Test profile on its confirmed tenant only' {
        Get-Refusal -Config (New-AppConfig) | Should -BeNullOrEmpty
        Get-Refusal -Config (New-AppConfig) -ConfirmTenant $script:OtherId | Should -BeLike '*not the confirmed tenant*'
        Get-Refusal -Config (New-AppConfig) -ConfirmTenant '' | Should -BeLike '*not the confirmed tenant*'
    }

    It 'refuses the profile without the opt-in, and the Production profile' {
        Get-Refusal -Config (New-AppConfig @{ AllowCertificateWrite = $false }) | Should -BeLike '*AllowCertificateWrite is not true*'
        Get-Refusal -Config (New-AppConfig) -Tenant 'prod' -ConfirmTenant $script:Production | Should -BeLike '*BackupOnly*'
        Get-Refusal -Config (New-AppConfig -Prod @{ Usage = 'BackupAndRestore' }) -Tenant 'prod' -ConfirmTenant $script:Production | Should -BeLike '*not Environment=Test*'
    }

    It 'refuses a tenant that a protected profile also targets, or a protected tenant it cannot identify' {
        Get-Refusal -Config (New-AppConfig -Prod @{ TenantId = $script:Target.ToUpperInvariant() }) | Should -BeLike "*protected profile 'prod'*"
        Get-Refusal -Config (New-AppConfig -More @{ source = @{ TenantId = $script:Target; AuthMode = 'Delegated'; Environment = 'Test'; Usage = 'BackupOnly' } }) | Should -BeLike "*protected profile 'source'*"
        Get-Refusal -Config (New-AppConfig -Prod @{ TenantId = 'corp-prod.onmicrosoft.com' }) | Should -BeLike '*by domain*'
        Get-Refusal -Config (New-AppConfig -More @{ broken = @{ TenantId = ''; AuthMode = 'Delegated' } }) | Should -BeLike "*'broken' cannot be read*"
    }

    It 'refuses AllowCertificateWrite in the configuration of <Case>' -ForEach @(
        @{ Case = 'a Production profile'; Change = @{ Environment = 'Production' } }
        @{ Case = 'a profile without Environment (Production by default)'; Change = @{ Environment = '' } }
        @{ Case = 'a BackupOnly profile'; Change = @{ Usage = 'BackupOnly' } }
        @{ Case = 'a delegated profile'; Change = @{ AuthMode = 'Delegated' } }
        @{ Case = 'a tenant named by domain'; Change = @{ TenantId = 'corp-test.onmicrosoft.com' } }
        @{ Case = 'a value that is not a boolean'; Change = @{ AllowCertificateWrite = 'yes' } }
    ) {
        { Get-IbrTenantProfile -Config (New-AppConfig $Change) -Tenant 'app' } | Should -Throw '*AllowCertificateWrite*'
    }

    It 'keeps restore and rollback of the command line and the window refused for every certificate profile' {
        Test-IbrTenantProfileWritable -TenantProfile (Get-IbrTenantProfile -Config (New-AppConfig) -Tenant 'app') | Should -BeLike '*read only*'
    }

    It 'the live tools accept it only in a campaign' {
        $config = New-AppConfig
        $tenantProfile = Get-IbrTenantProfile -Config $config -Tenant 'app'
        Test-IbrLiveTargetProfile -TenantProfile $tenantProfile -ConfirmTenant $script:Target | Should -BeLike '*read only*'
        Test-IbrLiveTargetProfile -TenantProfile $tenantProfile -ConfirmTenant $script:Target -ApplicationWrite | Should -BeLike '*read only*' -Because 'the protected tenants are unknown'
        Test-IbrLiveTargetProfile -TenantProfile $tenantProfile -ConfirmTenant $script:Target -ApplicationWrite -Config $config | Should -BeNullOrEmpty
    }
}

Describe 'Application write: session' {
    BeforeEach { Initialize-SignInMock; Set-SignedIn; Initialize-IbrFakeWritableGraph -Empty -Groups @() }
    AfterEach { Disconnect-IbrGraph; Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }

    It 'locks a certificate session read only when no write session was asked' {
        [void](Connect-App -WriteTenant '')
        { Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false } | Should -Throw '*locked read only*'
        Get-IbrGraphSessionMode | Should -Be 'ReadOnly'
        { Invoke-IbrGraphRequest -Method POST -Uri '/deviceAppManagement/mobileAppCategories' -Body @{ displayName = 'x' } } | Should -Throw '*read only*'
        $guard = Start-IbrLiveGuard -MaxWrites 1 -Confirm:$false
        { Open-IbrLiveWrite -Guard $guard -AllowedPattern @('^POST ') -Confirm:$false } | Should -Throw '*locked read only*'
        $guard.WriteOpen | Should -BeFalse
        [void](Stop-IbrLiveGuard -Guard $guard -Confirm:$false)
        @(Get-WriteText).Count | Should -Be 0
        Disconnect-IbrGraph
        { Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false } | Should -Not -Throw -Because 'the lock ends with the session'
    }

    It 'locks a BackupOnly session read only, with a delegated or a certificate sign-in' {
        Set-SignedIn -TenantId $script:Production -ClientId $script:OtherId
        [void](Connect-App -Tenant 'prod' -WriteTenant '')
        { Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false } | Should -Throw '*BackupOnly*'
        Set-SignedIn -TenantId $script:Production -AuthType 'Delegated'
        [void](Connect-App -Config (New-AppConfig -Prod @{ AuthMode = 'Delegated'; ClientId = ''; DelegatedSignIn = 'DeviceCode' }) -Tenant 'prod' -WriteTenant '')
        { Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false } | Should -Throw '*BackupOnly*'
    }

    It 'never signs in for a write session that is refused' {
        { Connect-App -Tenant 'prod' -WriteTenant $script:Production } | Should -Throw '*refused before any connection*'
        { Connect-App -WriteTenant $script:OtherId } | Should -Throw '*refused before any connection*'
        { Connect-App -Config (New-AppConfig @{ AllowCertificateWrite = $false }) } | Should -Throw '*refused before any connection*'
        { Connect-IbrGraph -TenantProfile (Get-IbrTenantProfile -Config (New-AppConfig) -Tenant 'app') -Scopes @('x') -ApplicationWriteTenant $script:Target } | Should -Throw '*configuration is needed*'
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Graph Connect-MgGraph -Times 0 -Exactly
    }

    Context 'sign-in message' {
        BeforeEach {
            $script:LogLines = [Collections.Generic.List[string]]::new()
            Set-IbrLogSink -Sink { param($Line, $Level) $script:LogLines.Add(('{0}|{1}' -f $Level, $Line)) } -Console $false
        }
        AfterEach { Set-IbrLogSink -Sink $null -Console $false }
        BeforeAll { function Get-SessionLine { @($script:LogLines | Where-Object { $_ -like '*Application session of tenant profile*' }) } }

        It 'says that the opted-in Test profile may write, in a campaign that asked for it' {
            [void](Connect-App)
            $line = @(Get-SessionLine)
            $line.Count | Should -Be 1
            $line[0] | Should -BeLike 'WARN|*writes are allowed on this test tenant only, within the protections of the campaign*'
            $line[0] | Should -Not -BeLike '*mandatory*'
        }

        It 'says that a read session of the opted-in Test profile is read only, without asking to remove its permissions' {
            [void](Connect-App -WriteTenant '')
            $line = @(Get-SessionLine)
            $line.Count | Should -Be 1
            $line[0] | Should -BeLike 'INFO|*this session is read only*only in a live validation campaign*'
            ($script:LogLines -join ' ') | Should -Not -BeLike '*remove them*'
            { Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false } | Should -Throw '*locked read only*'
        }

        It 'says that read only is mandatory for <Case>, and warns about its write permissions' -ForEach @(
            @{ Case = 'the Production BackupOnly profile'; Tenant = 'prod'; Prod = @{}; App = @{}; Label = 'Production, BackupOnly' }
            @{ Case = 'a Production BackupAndRestore profile'; Tenant = 'prod'; Prod = @{ Usage = 'BackupAndRestore' }; App = @{}; Label = 'Production, BackupAndRestore' }
            @{ Case = 'a Test profile without the opt-in'; Tenant = 'app'; Prod = @{}; App = @{ AllowCertificateWrite = $false }; Label = 'Test, BackupAndRestore' }
        ) {
            if ($Tenant -eq 'prod') { Set-SignedIn -TenantId $script:Production -ClientId $script:OtherId }
            [void](Connect-App -Config (New-AppConfig -App $App -Prod $Prod) -Tenant $Tenant -WriteTenant '')
            $line = @(Get-SessionLine)
            $line.Count | Should -Be 1
            $line[0] | Should -BeLike "WARN|*($Label): read only is mandatory*DeviceManagementApps.ReadWrite.All*remove them*"
            $line[0] | Should -Not -BeLike '*writes are allowed*'
            { Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false } | Should -Throw '*locked read only*'
        }

        It 'does not warn about a Production application that can only read' {
            Set-SignedIn -TenantId $script:Production -ClientId $script:OtherId
            $script:Context.Scopes = @('DeviceManagementApps.Read.All')
            [void](Connect-App -Tenant 'prod' -WriteTenant '')
            $line = @(Get-SessionLine)
            $line.Count | Should -Be 1
            $line[0] | Should -BeLike 'INFO|*read only is mandatory*'
        }
    }

    It 'stops at the sign-in on another tenant, another application or a delegated session' {
        foreach ($wrong in @(@{ TenantId = $script:OtherId }, @{ ClientId = $script:OtherId }, @{ AuthType = 'Delegated' })) {
            Set-SignedIn @wrong
            $caught = $null
            try { [void](Connect-App) } catch { $caught = $_.Exception }
            $caught.Message | Should -BeLike '*does not match*'
            $caught.Data['IbrExitCode'] | Should -Be 3
        }
    }

    It 'starts read only, then checks the tenant and the application before every write' {
        [void](Connect-App)
        Get-IbrGraphSessionMode | Should -Be 'ReadOnly'
        { Invoke-IbrGraphRequest -Method POST -Uri '/deviceAppManagement/mobileAppCategories' -Body @{ displayName = 'x' } } | Should -Throw '*read only*'
        Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
        foreach ($wrong in @(@{ TenantId = $script:OtherId }, @{ ClientId = $script:OtherId }, @{ AuthType = 'Delegated' })) {
            Set-SignedIn @wrong
            { Invoke-IbrGraphRequest -Method POST -Uri '/deviceAppManagement/mobileAppCategories' -Body @{ displayName = 'x' } } | Should -Throw '*not the application and tenant checked*'
        }
        $script:Context = $null
        { Invoke-IbrGraphRequest -Method POST -Uri '/deviceAppManagement/mobileAppCategories' -Body @{ displayName = 'x' } } | Should -Throw '*not the application and tenant checked*'
        @(Get-WriteText).Count | Should -Be 0
        Set-SignedIn
        { Invoke-IbrGraphRequest -Method POST -Uri '/deviceAppManagement/mobileAppCategories' -Body @{ displayName = 'x' } } | Should -Not -Throw
        @(Get-WriteText).Count | Should -Be 1
    }
}

Describe 'Application write: campaign' {
    BeforeAll {
        $root = Join-Path $TestDrive 'synthetic'
        $null = & pwsh -NoProfile -File (Join-Path $script:AppRoot 'Tools\SyntheticBackups\SmartM365-IntuneBackupRecovery-New-SyntheticBackup.ps1') -Scenario S11 -OutputRoot $root 2>&1
        if ($LASTEXITCODE -ne 0) { throw "Synthetic backup S11 failed (exit $LASTEXITCODE)." }
        $script:Backup = @(Get-ChildItem -LiteralPath $root -Directory | Get-ChildItem -Directory)[0].FullName
        $script:ConfigFile = Join-Path $TestDrive 'config.json'
        $script:Inventory = Join-Path $TestDrive 'prerequisites.json'
        function Invoke-AppCampaign([hashtable]$Change = @{}, [psobject]$Config = (New-AppConfig), [switch]$DryRunOnly) {
            Set-Content -LiteralPath $script:ConfigFile -Value (ConvertTo-Json $Config -Depth 6) -Encoding utf8NoBOM
            $document = New-IbrLiveTypeCampaign -Name ([string]$Change['name']) -Tenant 'app' -ConfirmTenant $script:Target -TypeKey AppCategory -SourceId 'a1b2c3d4-0011-4000-8000-1b7e57000101' -CollectionPath $script:Path -CreateBackup $script:Backup -PrerequisiteInventory $script:Inventory -VerifyDelaySeconds 0
            $document['namePrefix'] = 'IBR-TEST'
            $document['allowList'] = @(@{ method = 'POST'; path = $script:Path }, @{ method = 'DELETE'; path = "$script:Path/{id}" })
            foreach ($name in $Change.Keys) { $document[$name] = $Change[$name] }
            if ($DryRunOnly) { $document['steps'] = @($document['steps'])[0..0] }
            Invoke-IbrLiveCampaign -Campaign (ConvertTo-IbrLiveCampaign -Document $document) -AppRoot $script:AppRoot -ConfigPath $script:ConfigFile -AllowWrite:(-not $DryRunOnly) -Confirm:$false
        }
    }
    BeforeEach {
        Initialize-SignInMock
        Set-SignedIn
        Initialize-IbrFakeWritableGraph -Empty -Groups @()
        $tag = [string](Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/roleScopeTags' -Body @{ displayName = 'IBR-TEST - Tag'; description = ''; isBuiltIn = $false }).id
        $script:IbrFakeStore.Writes.Clear()
        Save-IbrJsonFile -Path $script:Inventory -Confirm:$false -InputObject ([pscustomobject]@{ tenantId = $script:Target; objects = @([pscustomobject]@{ key = 'scopetag-tag'; kind = 'ScopeTag'; id = $tag; displayName = 'IBR-TEST - Tag' }) })
    }
    AfterEach { Disconnect-IbrGraph }

    It 'creates and deletes one category with the real sign-in path, evidence kept apart' {
        $summary = Invoke-AppCampaign @{ name = 'app-only' }
        $summary.problems | Should -BeNullOrEmpty
        $summary.status | Should -Be 'Passed'
        $summary.signIns | Should -Be 1
        $summary.authMode | Should -Be 'Certificate'
        $summary.authType | Should -Be 'AppOnly'
        $summary.tenantProfile | Should -Be 'app'
        $summary.folder | Should -BeLike '*\LiveValidation-AppOnly\*'
        $writes = @(Get-WriteText)
        $writes.Count | Should -Be 2
        $writes[0] | Should -Be 'POST /deviceAppManagement/mobileAppCategories'
        $writes[1] | Should -BeLike 'DELETE /deviceAppManagement/mobileAppCategories/*'
        $summary.objectsLeft | Should -BeNullOrEmpty
        Test-Path -LiteralPath (Join-Path $TestDrive 'data\LiveValidation') | Should -BeFalse
    }

    It 'locks the session of a campaign of dry runs' {
        Mock -ModuleName SmartM365.IntuneBackupRecovery.LiveValidation Connect-IbrGraph { $script:Asked = $PesterBoundParameters; throw 'stop here' }
        [void](Invoke-AppCampaign @{ name = 'app-dry' } -DryRunOnly)
        $script:Asked.Contains('ApplicationWriteTenant') | Should -BeFalse
    }

    It 'refuses a write campaign <Case>, before any sign-in' -ForEach @(
        @{ Case = 'without an allow list'; Change = @{ name = 'nolist'; allowList = @() } }
        @{ Case = 'without a name prefix'; Change = @{ name = 'noprefix'; namePrefix = '' } }
        @{ Case = 'with another name prefix'; Change = @{ name = 'otherprefix'; namePrefix = 'Contoso' } }
    ) {
        { Invoke-AppCampaign $Change } | Should -Throw '*read only*'
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Graph Connect-MgGraph -Times 0 -Exactly
        @(Get-WriteText).Count | Should -Be 0
    }

    It 'accepts <Name> only as an exact name and only for its collection' -ForEach @(
        @{ Name = 'IBRTEST G Autopilot'; Own = '/beta/deviceManagement/windowsAutopilotDeploymentProfiles'; Other = '/beta/deviceManagement/notificationMessageTemplates' }
    ) {
        $test = { param($Prefix, [string[]]$Path) Test-IbrLiveCampaignApplicationWrite -Campaign ([pscustomobject]@{ NamePrefix = $Prefix; AllowList = @($Path | ForEach-Object { [pscustomobject]@{ method = 'POST'; path = $_ } }) }) }
        $module = Get-Module SmartM365.IntuneBackupRecovery.LiveCampaign
        & $module $test $Name @($Own, "$Own/{id}/assignments") | Should -BeTrue
        & $module $test $Name @($Own, $Other) | Should -BeFalse
        & $module $test $Name @("${Own}Other") | Should -BeFalse
        foreach ($prefix in @('IBRTEST', 'IBRTEST G', 'IBRTEST G Notification', "$Name 2", $Name.ToLowerInvariant())) { & $module $test $prefix @($Own) | Should -BeFalse -Because $prefix }
        $registry = [pscustomobject]@{ File = (Join-Path $TestDrive 'exact.json'); Ids = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase); Entries = [Collections.Generic.List[object]]::new(); Refused = [Collections.Generic.List[string]]::new(); Errors = [Collections.Generic.List[string]]::new(); Step = $null }
        $filter = New-IbrLiveCampaignWriteFilter -AllowList @([pscustomobject]@{ method = 'POST'; path = $Own }) -Registry $registry -NamePrefix $Name
        & $filter.Check 'POST' $Own (ConvertTo-Json @{ displayName = $Name }) | Should -BeNullOrEmpty
        & $filter.Check 'POST' $Own (ConvertTo-Json @{ displayName = "$Name 2" }) | Should -Match 'not an object of the campaign'
        & $filter.Check 'POST' $Own (ConvertTo-Json @{ displayName = 'Contoso' }) | Should -Match 'not an object of the campaign'
    }

    It 'refuses a write campaign on a profile that is not opted in or shares a protected tenant' {
        { Invoke-AppCampaign @{ name = 'noopt' } -Config (New-AppConfig @{ AllowCertificateWrite = $false }) } | Should -Throw '*AllowCertificateWrite*'
        { Invoke-AppCampaign @{ name = 'shared' } -Config (New-AppConfig -Prod @{ TenantId = $script:Target }) } | Should -Throw '*protected profile*'
        @(Get-WriteText).Count | Should -Be 0
    }

    It 'stops before the first step when the application changed after the sign-in' {
        $tenantProfile = Get-IbrTenantProfile -Config (New-AppConfig) -Tenant 'app'
        $connection = [pscustomobject]@{ TenantId = $script:Target }
        { Assert-IbrLiveCampaignSession -Connection $connection -ConfirmTenant $script:Target -Context $script:Context -TenantProfile $tenantProfile } | Should -Not -Throw
        Set-SignedIn -ClientId $script:OtherId
        { Assert-IbrLiveCampaignSession -Connection $connection -ConfirmTenant $script:Target -Context $script:Context -TenantProfile $tenantProfile } | Should -Throw '*not the application*'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBzpf1NpaBKSkBj
# Z65AHa1EsLQaycXiRiuUjGefuEbCB6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEICBhBg1ixVs6JjuOYLAJvAB9Ny32mdE3HdSQbwjpF/0uMA0GCSqG
# SIb3DQEBAQUABIIBgJP2quTy8NkaoDVJ3nDAUFVddwZLN2UB30Hl2lGGgSLMPKac
# tMsLXVtfOUEXb+veYIMp6vqAywC1esrUGYNN74PyGFAssULRosp5ub3pCpIW/cf0
# 0Il7DHW3lNQFzqrnY+NncxD7coWmEOWwv4w/Lm2fr5LOEzZt2gSSPO85FGBCSU/O
# lUP3/5Q55cQb4OFWh63dKW5lJO8UTcv2/aBKhOFhWd1mbg9rX9hYH2+kCtwDc2Xo
# VDvSoISJAeigMXvxf7Q0nITqt+UHxeQrYvh6S6NXJgtv92BF+hCXUY5qNq+39jHz
# YcDDfiUWHa0URCqV65V/BPoBV8jKCzpU+v9Ws/FVzoxCeovOoM0o6V63xIhYkYg8
# XUU2PxszCCGLzRY/4DFfHK1DZFZ1AlnKns8JMYBqyVqgLfHe5CZbWnkAmFopP0rx
# ippnYRxizak9LRAGRqXknlG1Zu2lzyu6IzYXEqKGgU/0wEM0PXFQSR/5b3u25loS
# Rr6EcaKXsDzHbdssnKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MDhaMC8GCSqGSIb3DQEJBDEiBCB0lKQJlZbgOpJAKjxJNQvfdTCFlW3YUpZ1gkBu
# RmaTOzANBgkqhkiG9w0BAQEFAASCAgCP36QjPqk5jPCeh1EM+StLz2+DzMvUctf5
# ecRXW20KRRH4u/s3ZNHHGWorOeQV1Xmm4H078RvSwADy1XMsZOfzTAwGkmcPer6c
# qPIRMirRgvPhZ60WxX+Yd4cROPzkwdP5DvT4K6aonZ5G4e0c8TL5JMUyGR5HXL1m
# D0rTDua/JsZjgrQvpeEhymI8gHe99TmfC+41hGlpB/gHXjGBiYL+CAqq9GGlIt2N
# PO87mRdbAvjb71+nJEkm2qhRQdzb7kB9pkOzulUSF+eT0TF3yT4SvEfp/OxfCOXL
# 2B2EtHFDnJa/VfucmdKzcy1mxzvmOAydvxaKrUjvwa5TiyPi67koFKUS1zv1VQqG
# 4uc7cCIQAzsL/aJpfP90xBO0njKFfJso0A6TbpCzBi9FKoroDH1x56A4Zos4D3CQ
# qL67wZnzPDkJWrXxX4AAMajOms0c4Xp4W734gf1y7g24odM3kw6wHbzvLYEFTy9I
# YJRIUBDvVsbjBszvoGQtx29fx0JcFgmzVRK4K/u/L8fwPRrpEbEf5u3LTdvFpg3/
# RiXWAB1AvdcRhPe8D6nHN7AihtjfiLqgzvIi0+A1eZK9J7fTue2mE/sIYM5SHAby
# Jqnw6eBR3YvPMmwdfNCOEiK9H7LDCCu6tgOJ02qFWDgBgC87bVmkgxyJRu/yrW5v
# pNpLMdfVkg==
# SIG # End signature block
