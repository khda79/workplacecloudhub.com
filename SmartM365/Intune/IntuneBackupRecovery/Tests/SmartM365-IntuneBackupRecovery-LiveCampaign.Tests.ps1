#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the live validation campaign (one Graph sign-in for several scenarios):
    offline refusals, a full D1 to D5 campaign on the stateful fake tenant, session lost or
    expired before and during a step, tenant changed, sign-in failure, dry run that fails.
    The sign-in, the Graph context and the sign-out are test seams; no network request is sent.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Protection.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    Import-Module (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveValidation.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveCampaign.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    # One evidence root per campaign: evidence folders are named by second and scenario.
    $script:LiveRoot = Join-Path $TestDrive 'live'
    $script:RunRoot = Join-Path $TestDrive 'runs'
    $script:Config = Join-Path $TestDrive 'config.json'
    $config = [ordered]@{
        Tenants = [ordered]@{ test = [ordered]@{ TenantId = $script:TargetTenant; AuthMode = 'Delegated'; DelegatedSignIn = 'Auto'; ClientId = ''; CertificateThumbprint = ''; Environment = 'Test'; Usage = 'BackupAndRestore'; RequireEncryption = $false } }
        Paths   = [ordered]@{ LogDirectory = (Join-Path $TestDrive 'Logs'); BackupRoot = (Join-Path $TestDrive 'Backups'); RunRoot = $script:RunRoot }
    }
    Set-Content -LiteralPath $script:Config -Value (ConvertTo-Json $config -Depth 5) -Encoding utf8NoBOM

    $tool = Join-Path $script:AppRoot 'Tools\SyntheticBackups\SmartM365-IntuneBackupRecovery-New-SyntheticBackup.ps1'
    $root = Join-Path $TestDrive 'synthetic-S11'
    $null = & pwsh -NoProfile -File $tool -Scenario S11 -OutputRoot $root 2>&1
    if ($LASTEXITCODE -ne 0) { throw "Synthetic backup S11 failed (exit $LASTEXITCODE)." }
    $script:Backup = @(Get-ChildItem -LiteralPath $root -Directory | Get-ChildItem -Directory)[0].FullName
    $root12 = Join-Path $TestDrive 'synthetic-S12'
    $null = & pwsh -NoProfile -File $tool -Scenario S12 -OutputRoot $root12 2>&1
    if ($LASTEXITCODE -ne 0) { throw "Synthetic backup S12 failed (exit $LASTEXITCODE)." }
    $script:Backup12 = @(Get-ChildItem -LiteralPath $root12 -Directory | Get-ChildItem -Directory)[0].FullName
    $script:Key = 'AppCategory|a1b2c3d4-0011-4000-8000-1b7e57000101'
    $script:Path = '/beta/deviceAppManagement/mobileAppCategories'
    # The fake tenant records writes without the API version.
    $script:Written = '/deviceAppManagement/mobileAppCategories'
    $script:Inventory = Join-Path $TestDrive 'prerequisites.json'

    function Reset-FakeTenant {
        Initialize-IbrFakeWritableGraph -Empty -Groups @()
        Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
        $tag = [string](Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/roleScopeTags' -Api beta -Body @{ displayName = 'IBR-TEST - Tag'; description = ''; isBuiltIn = $false }).id
        $script:IbrFakeStore.Writes.Clear()
        Save-IbrJsonFile -Path $script:Inventory -Confirm:$false -InputObject ([pscustomobject]@{ tenantId = $script:TargetTenant; objects = @([pscustomobject]@{ key = 'scopetag-tag'; kind = 'ScopeTag'; id = $tag; displayName = 'IBR-TEST - Tag' }) })
        $script:Seams = [pscustomobject]@{ Connects = 0; Disconnects = 0; ContextCalls = 0; Scopes = @(); ContextAfter = 99; ContextTenant = $script:TargetTenant }
    }
    function Get-Seam {
        $seams = $script:Seams
        return @{
            Connect    = { param($Config, $TenantProfile, $ConfirmTenant, $Scopes) [void]$Config; [void]$TenantProfile; $seams.Connects++; $seams.Scopes = @($Scopes); [pscustomobject]@{ TenantId = $ConfirmTenant; Scopes = @($Scopes) } }.GetNewClosure()
            Disconnect = { $seams.Disconnects++ }.GetNewClosure()
            Context    = { $seams.ContextCalls++; if ($seams.ContextCalls -gt $seams.ContextAfter) { return $null }; [pscustomobject]@{ TenantId = $seams.ContextTenant } }.GetNewClosure()
        }
    }
    function New-Campaign([object[]]$Steps, [string]$Name = 'unit') {
        ConvertTo-IbrLiveCampaign -Document @{ name = $Name; tenant = 'test'; confirmTenant = $script:TargetTenant; prerequisiteInventory = $script:Inventory; steps = $Steps }
    }
    function Get-D1D5Step {
        $restore = @{ backupPath = $script:Backup; mode = 'MissingOnly'; includeKey = @($script:Key); expectedAction = @('Create:AppCategory'); expectedWrite = @("POST $script:Path") }
        $rollback = @{ runFolder = '{{runFolder:d1}}'; expectedOperation = @('CREATE:AppCategory'); expectedWrite = @("DELETE $script:Path/{{targetId:d1:AppCategory}}"); expectedJournalSha256 = '{{journalSha256:d1}}'; verifyDelaySeconds = 0 }
        return @(
            (@{ tool = 'Restore'; scenario = 'd1-dry' } + $restore)
            (@{ tool = 'Restore'; scenario = 'd1'; execute = $true; maxWrites = 1; afterDryRun = 'd1-dry' } + $restore)
            (@{ tool = 'Rollback'; scenario = 'd4-dry' } + $rollback)
            (@{ tool = 'Rollback'; scenario = 'd4'; execute = $true; maxWrites = 1; afterDryRun = 'd4-dry' } + $rollback)
            @{ tool = 'Verify'; scenario = 'd5'; runFolder = '{{runFolder:d1}}'; prerequisiteBaseline = '{{summary:d1-dry}}' }
        )
    }
    function Invoke-Campaign($Campaign, [switch]$AllowWrite) {
        $seam = Get-Seam
        Invoke-IbrLiveCampaign -Campaign $Campaign -AppRoot $script:AppRoot -ConfigPath $script:Config -OutputRoot (Join-Path $script:LiveRoot $Campaign.Name) -AllowWrite:$AllowWrite -Connect $seam.Connect -Disconnect $seam.Disconnect -Context $seam.Context -Confirm:$false
    }
    function Get-WriteText { @($script:IbrFakeStore.Writes | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) }
}

AfterAll {
    Set-IbrGraphTransport -Transport $null
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false
    Set-IbrLogPath -Path ''
    Clear-IbrFakeGraph
}

Describe 'Live campaign: offline checks before any sign-in' {
    BeforeEach { Reset-FakeTenant }

    It 'accepts the D1 to D5 campaign with -AllowWrite' {
        Test-IbrLiveCampaign -Campaign (New-Campaign (Get-D1D5Step)) -AllowWrite | Should -BeNullOrEmpty
    }

    It 'refuses <Case> and never signs in' -ForEach @(
        @{ Case = 'a write without -AllowWrite'; Change = { param($s) $s }; AllowWrite = $false; Expected = '*-AllowWrite*' }
        @{ Case = 'a write without its dry run'; Change = { param($s) $s[1].Remove('afterDryRun'); $s }; AllowWrite = $true; Expected = '*afterDryRun*' }
        @{ Case = 'a write whose dry run differs'; Change = { param($s) $s[1].expectedWrite = @("POST $script:Path", "PATCH $script:Path/x"); $s }; AllowWrite = $true; Expected = '*differs on ExpectedWrite*' }
        @{ Case = 'a write without MaxWrites'; Change = { param($s) $s[1].Remove('maxWrites'); $s }; AllowWrite = $true; Expected = '*MaxWrites*' }
        @{ Case = 'a scenario name used twice'; Change = { param($s) $s[4].scenario = 'd1'; $s }; AllowWrite = $true; Expected = '*never runs a step twice*' }
        @{ Case = 'an unknown parameter'; Change = { param($s) $s[0].tenantId = 'x'; $s }; AllowWrite = $true; Expected = "*unknown parameter 'tenantId'*" }
        @{ Case = 'a placeholder to a later step'; Change = { param($s) $s[0].mappingFile = '{{summary:d5}}'; $s }; AllowWrite = $true; Expected = '*names no earlier step*' }
        @{ Case = 'a verification that writes'; Change = { param($s) $s[4].execute = $true; $s[4].maxWrites = 1; $s }; AllowWrite = $true; Expected = "*unknown parameter 'execute' for the Verify tool*" }
    ) {
        $steps = & $Change (Get-D1D5Step)
        $campaign = New-Campaign $steps
        (Test-IbrLiveCampaign -Campaign $campaign -AllowWrite:$AllowWrite) -join ' ' | Should -BeLike $Expected
        { Invoke-Campaign $campaign -AllowWrite:$AllowWrite } | Should -Throw '*refused before any sign-in*'
        $script:Seams.Connects | Should -Be 0
        @(Get-WriteText).Count | Should -Be 0
    }

    It 'detects an expired or signed-out session from the Graph error text' {
        Test-IbrLiveSessionExpired -Message @('GET /beta/x failed (HTTP 401): InvalidAuthenticationToken') | Should -BeTrue
        Test-IbrLiveSessionExpired -Message @('AADSTS700082: The refresh token has expired') | Should -BeTrue
        Test-IbrLiveSessionExpired -Message @('GET /beta/x failed (HTTP 403): Application must have one of the following scopes') | Should -BeFalse
        Test-IbrLiveSessionExpired -Message @() | Should -BeFalse
    }
}

Describe 'Live campaign: D1 to D5 in one session on the fake tenant' {
    BeforeAll {
        Reset-FakeTenant
        $script:Full = Invoke-Campaign (New-Campaign (Get-D1D5Step) -Name 'full') -AllowWrite
    }

    It 'passes with one sign-in, one sign-out and the tenant checked before each of the five steps' {
        $script:Full.status | Should -Be 'Passed' -Because (@($script:Full.problems) + @($script:Full.steps | ForEach-Object { $_.problems }) -join '; ')
        $script:Seams.Connects | Should -Be 1
        $script:Full.signIns | Should -Be 1
        $script:Seams.Disconnects | Should -Be 1
        $script:Full.disconnected | Should -BeTrue
        $script:Seams.ContextCalls | Should -Be 5
        @($script:Full.steps.status) | Should -Be @('DryRunPassed', 'Passed', 'DryRunPassed', 'Passed', 'Passed')
    }

    It 'asks at the sign-in for the read and write scopes of every step, and nothing more' {
        @($script:Seams.Scopes | Sort-Object) | Should -Be @('DeviceManagementApps.Read.All', 'DeviceManagementApps.ReadWrite.All', 'DeviceManagementConfiguration.Read.All', 'DeviceManagementRBAC.Read.All', 'Group.Read.All')
    }

    It 'sent exactly the two planned writes: the POST of D1 and the DELETE of D4 on the created id' {
        $writes = @(Get-WriteText)
        $writes.Count | Should -Be 2
        $writes[0] | Should -Be "POST $script:Written"
        $writes[1] | Should -Match ('^DELETE ' + [regex]::Escape($script:Written) + '/[0-9a-f-]{36}$')
    }

    It 'keeps separate evidence per step and a campaign summary' {
        $folders = @($script:Full.steps.folder)
        @($folders | Select-Object -Unique).Count | Should -Be 5
        foreach ($folder in $folders) {
            Test-Path -LiteralPath (Join-Path $folder 'summary.json') | Should -BeTrue
            Test-Path -LiteralPath (Join-Path $folder 'SmartM365-IntuneBackupRecovery.log') | Should -BeTrue
            Test-Path -LiteralPath (Join-Path $folder 'steps.jsonl') | Should -BeTrue
        }
        $saved = Get-Content -LiteralPath (Join-Path $script:Full.folder 'campaign.json') -Raw | ConvertFrom-Json
        $saved.status | Should -Be 'Passed'
        $saved.signIns | Should -Be 1
        (Get-Content -LiteralPath (Join-Path $script:Full.folder 'SmartM365-IntuneBackupRecovery.log') -Raw) | Should -BeLike '*one sign-in for the scopes*'
        (Get-Content -LiteralPath (Join-Path $folders[1] 'SmartM365-IntuneBackupRecovery.log') -Raw) | Should -BeLike '*same Graph session, no new sign-in*'
    }

    It 'gave the rollback the journal fingerprint taken at the end of D1, and D5 found the category absent' {
        $d1 = $script:Full.steps[1]
        $d1.journalSha256 | Should -Match '^[0-9A-F]{64}$'
        $d4 = Get-Content -LiteralPath (Join-Path $script:Full.steps[3].folder 'summary.json') -Raw | ConvertFrom-Json
        $d4.status | Should -Be 'Passed'
        $categories = $script:IbrFakeStore.Collections['/deviceAppManagement/mobileAppCategories']
        $(if ($null -eq $categories) { 0 } else { $categories.Count }) | Should -Be 0
    }
}

Describe 'Live campaign: stops cleanly, never repeats a write' {
    BeforeEach { Reset-FakeTenant }

    It 'stops with SessionExpired when the session is gone before a step; the steps after are not run' {
        $script:Seams.ContextAfter = 2
        $seam = Get-Seam
        $summary = Invoke-IbrLiveCampaign -Campaign (New-Campaign (Get-D1D5Step) -Name 'gone') -AppRoot $script:AppRoot -ConfigPath $script:Config -OutputRoot (Join-Path $script:LiveRoot 'gone') -AllowWrite -Connect $seam.Connect -Disconnect $seam.Disconnect -Context $seam.Context -Confirm:$false
        $summary.status | Should -Be 'SessionExpired'
        @($summary.steps.status) | Should -Be @('DryRunPassed', 'Passed', 'NotRun', 'NotRun', 'NotRun')
        @(Get-WriteText) | Should -Be @("POST $script:Written")
        $script:Seams.Connects | Should -Be 1
        $summary.disconnected | Should -BeTrue
        Get-IbrLiveCampaignExitCode -Status $summary.status | Should -Be 4
    }

    It 'stops with SessionExpired when Graph answers HTTP 401 during a step, and does not retry it' {
        $inner = Get-IbrGraphTransport
        $newError = ${function:New-IbrFakeHttpException}
        $state = [pscustomobject]@{ Expired = $false; AfterExpiry = 0 }
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            if ($state.Expired) { $state.AfterExpiry++; throw (& $newError -StatusCode 401 -Message 'InvalidAuthenticationToken: Lifetime validation failed, the token is expired.') }
            $answer = & $inner $Method $Uri $Body
            if ($Method -eq 'POST' -and ([Uri]$Uri).AbsolutePath -like '*/mobileAppCategories') { $state.Expired = $true }
            return $answer
        }.GetNewClosure()
        try { $summary = Invoke-Campaign (New-Campaign (Get-D1D5Step) -Name 'expired') -AllowWrite }
        finally { Set-IbrGraphTransport -Transport $inner }
        $summary.status | Should -Be 'SessionExpired' -Because (@($summary.problems) -join '; ')
        $summary.steps[1].status | Should -Not -BeIn @('Passed', 'DryRunPassed')
        @($summary.steps | Select-Object -Skip 2 | ForEach-Object status) | Should -Be @('NotRun', 'NotRun', 'NotRun')
        @(Get-WriteText) | Should -Be @("POST $script:Written")
        $summary.disconnected | Should -BeTrue
    }

    It 'stops before a step when the session is signed in to another tenant' {
        $script:Seams.ContextTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
        $summary = Invoke-Campaign (New-Campaign (Get-D1D5Step) -Name 'other') -AllowWrite
        $summary.status | Should -Be 'Stopped'
        @($summary.steps.status | Select-Object -Unique) | Should -Be @('NotRun')
        @(Get-WriteText).Count | Should -Be 0
        $summary.disconnected | Should -BeTrue
    }

    It 'reports a failed sign-in once, runs no step and sends no request' {
        $seam = Get-Seam
        $failing = { param($Config, $TenantProfile, $ConfirmTenant, $Scopes) [void]$Config; [void]$TenantProfile; [void]$ConfirmTenant; [void]$Scopes; $e = [InvalidOperationException]::new('Sign-in failed or was canceled (not retried)'); $e.Data['IbrExitCode'] = 3; throw $e }
        Start-IbrGraphRequestJournal -Confirm:$false
        $summary = Invoke-IbrLiveCampaign -Campaign (New-Campaign (Get-D1D5Step) -Name 'signin') -AppRoot $script:AppRoot -ConfigPath $script:Config -OutputRoot (Join-Path $script:LiveRoot 'signin') -AllowWrite -Connect $failing -Disconnect $seam.Disconnect -Context $seam.Context -Confirm:$false
        $requests = @(Get-IbrGraphRequestJournal); Stop-IbrGraphRequestJournal -Confirm:$false
        $summary.status | Should -Be 'SignInFailed'
        Get-IbrLiveCampaignExitCode -Status $summary.status | Should -Be 3
        @($summary.steps.status | Select-Object -Unique) | Should -Be @('NotRun')
        $requests.Count | Should -Be 0
    }

    It 'does not run a write when its dry run did not pass' {
        $steps = Get-D1D5Step
        foreach ($index in 0, 1) { $steps[$index].expectedAction = @('Update:AppCategory') }
        $summary = Invoke-Campaign (New-Campaign $steps -Name 'drystop') -AllowWrite
        $summary.status | Should -Be 'Stopped'
        $summary.steps[0].status | Should -Be 'Stopped'
        @($summary.steps | Select-Object -Skip 1 | ForEach-Object status | Select-Object -Unique) | Should -Be @('NotRun')
        @(Get-WriteText).Count | Should -Be 0
    }

    It 'the script refuses a -ConfirmTenant that is not the one of the campaign file, before any sign-in' {
        $file = Join-Path $TestDrive 'campaign.json'
        Set-Content -LiteralPath $file -Value (ConvertTo-Json @{ name = 'script'; tenant = 'test'; confirmTenant = $script:TargetTenant; steps = @(@{ tool = 'Verify'; scenario = 'v'; runFolder = $script:RunRoot }) } -Depth 5) -Encoding utf8NoBOM
        $output = & pwsh -NoProfile -File (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365-IntuneBackupRecovery-LiveCampaign.ps1') -CampaignFile $file -ConfirmTenant '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64' -ConfigPath $script:Config -OutputRoot $script:LiveRoot 2>&1
        $LASTEXITCODE | Should -Be 1
        ($output -join ' ') | Should -BeLike '*is not the confirmTenant of the campaign file*'
    }
}

Describe 'Live campaign: generated D1 to D5 campaigns' {
    It 'App category: no update, five steps, the writes of D1 and D4 only' {
        $document = New-IbrLiveTypeCampaign -Name 'ac' -Tenant 'test' -ConfirmTenant $script:TargetTenant -TypeKey AppCategory -SourceId 'a1b2c3d4-0011-4000-8000-1b7e57000101' -CollectionPath $script:Path -CreateBackup $script:Backup -PrerequisiteInventory $script:Inventory
        $campaign = ConvertTo-IbrLiveCampaign -Document $document
        @($campaign.Steps.Scenario) | Should -Be @('ac-d1-dry', 'ac-d1', 'ac-d4-dry', 'ac-d4', 'ac-d5')
        Test-IbrLiveCampaign -Campaign $campaign -AllowWrite | Should -BeNullOrEmpty
        $campaign.Steps[3].Parameters['ExpectedWrite'] | Should -Be @("DELETE $script:Path/{{targetId:ac-d1}}")
    }
}

Describe 'Live campaign: permissions limited to what the steps select' {
    BeforeEach { Reset-FakeTenant }

    It 'a campaign of dry runs asks for read permissions only, of the selected type only' {
        $steps = @(@{ tool = 'Restore'; scenario = 'tag-dry'; backupPath = $script:Backup; mode = 'MissingOnly'; includeKey = @('ScopeTag|911'); expectedAction = @('Create:ScopeTag'); expectedWrite = @('POST /beta/deviceManagement/roleScopeTags') })
        $summary = Invoke-Campaign (New-Campaign $steps -Name 'readonly')
        $summary.status | Should -Be 'Passed' -Because (@($summary.problems) + @($summary.steps | ForEach-Object { $_.problems }) -join '; ')
        @($script:Seams.Scopes | Where-Object { $_ -like '*ReadWrite*' }) | Should -BeNullOrEmpty
        @($script:Seams.Scopes | Sort-Object) | Should -Be @('DeviceManagementConfiguration.Read.All', 'DeviceManagementRBAC.Read.All', 'Group.Read.All')
    }

    It 'a write step adds the write permission of its own type only' {
        $restore = @{ backupPath = $script:Backup; mode = 'MissingOnly'; includeKey = @($script:Key); expectedAction = @('Create:AppCategory'); expectedWrite = @("POST $script:Path") }
        $steps = @((@{ tool = 'Restore'; scenario = 'w-dry' } + $restore), (@{ tool = 'Restore'; scenario = 'w'; execute = $true; maxWrites = 1; afterDryRun = 'w-dry' } + $restore))
        $summary = Invoke-Campaign (New-Campaign $steps -Name 'onewrite') -AllowWrite
        $summary.status | Should -Be 'Passed' -Because (@($summary.problems) -join '; ')
        @($script:Seams.Scopes | Where-Object { $_ -like '*ReadWrite*' }) | Should -Be @('DeviceManagementApps.ReadWrite.All')
    }
}

Describe 'Live campaign: Scope Tag D1 to D5 in one session on the fake tenant' {
    BeforeAll {
        Reset-FakeTenant
        $script:TagPath = '/beta/deviceManagement/roleScopeTags'
        $script:TagWritten = '/deviceManagement/roleScopeTags'
        $script:PrereqTag = [string](Get-Content -LiteralPath $script:Inventory -Raw | ConvertFrom-Json).objects[0].id
        $document = New-IbrLiveTypeCampaign -Name 'scopetag' -Tenant 'test' -ConfirmTenant $script:TargetTenant -TypeKey ScopeTag -SourceId '911' -CollectionPath $script:TagPath -CreateBackup $script:Backup -UpdateBackup $script:Backup12 -PrerequisiteInventory $script:Inventory -VerifyDelaySeconds 0
        $script:TagCampaign = ConvertTo-IbrLiveCampaign -Document $document
        $script:TagFile = Join-Path $TestDrive 'scopetag.json'
        Set-Content -LiteralPath $script:TagFile -Value (ConvertTo-Json $document -Depth 8) -Encoding utf8NoBOM
        $script:Tag = Invoke-Campaign $script:TagCampaign -AllowWrite
    }

    It 'has nine steps: create, update, rollback of the update, rollback of the creation, verification, a dry run before each write' {
        @($script:TagCampaign.Steps.Scenario) | Should -Be @('scopetag-d1-dry', 'scopetag-d1', 'scopetag-d2-dry', 'scopetag-d2', 'scopetag-d3-dry', 'scopetag-d3', 'scopetag-d4-dry', 'scopetag-d4', 'scopetag-d5')
        @($script:TagCampaign.Steps | Where-Object { [bool]$_.Parameters['Execute'] } | ForEach-Object AfterDryRun) | Should -Be @('scopetag-d1-dry', 'scopetag-d2-dry', 'scopetag-d3-dry', 'scopetag-d4-dry')
        (ConvertTo-IbrLiveCampaign -Document (Get-Content -LiteralPath $script:TagFile -Raw | ConvertFrom-Json) | ForEach-Object { Test-IbrLiveCampaign -Campaign $_ -AllowWrite }) | Should -BeNullOrEmpty -Because 'the campaign file written to disk is accepted'
    }

    It 'passes with one sign-in for the nine steps, the tenant checked before each, one sign-out' {
        $script:Tag.status | Should -Be 'Passed' -Because (@($script:Tag.problems) + @($script:Tag.steps | ForEach-Object { $_.problems }) -join '; ')
        @($script:Tag.steps.status) | Should -Be @('DryRunPassed', 'Passed', 'DryRunPassed', 'Passed', 'DryRunPassed', 'Passed', 'DryRunPassed', 'Passed', 'Passed')
        $script:Seams.Connects | Should -Be 1
        $script:Seams.ContextCalls | Should -Be 9
        $script:Seams.Disconnects | Should -Be 1
    }

    It 'asks for the scope tag permissions only (plus the group and prerequisite reads)' {
        @($script:Seams.Scopes | Sort-Object) | Should -Be @('DeviceManagementConfiguration.Read.All', 'DeviceManagementRBAC.Read.All', 'DeviceManagementRBAC.ReadWrite.All', 'Group.Read.All')
    }

    It 'wrote exactly POST, PATCH (update), PATCH (rollback) and DELETE, all on the created tag; never the prerequisite tag nor Default' {
        $writes = @(Get-WriteText)
        $writes.Count | Should -Be 4
        $writes[0] | Should -Be "POST $script:TagWritten"
        $id = [string]$script:Tag.steps[1].targetId
        if (-not $id) { $id = ($writes[1] -split '/')[-1] }
        $writes[1..3] | Should -Be @("PATCH $script:TagWritten/$id", "PATCH $script:TagWritten/$id", "DELETE $script:TagWritten/$id")
        @($script:IbrFakeStore.Writes | Where-Object { $_.Path -like "*/roleScopeTags/$($script:PrereqTag)*" -or $_.Path -like '*/roleScopeTags/0' }).Count | Should -Be 0
        (ConvertTo-Json -InputObject @($script:IbrFakeStore.Writes.Body) -Depth 30 -Compress) | Should -Not -Match '"911"|"912"' -Because 'no source id is sent'
    }

    It 'read only the scope tags, the groups and the prerequisites: no other type' {
        # Each step keeps its own request list (the guard restarts the request journal per step).
        $requests = @($script:Tag.steps | ForEach-Object { (Get-Content -LiteralPath (Join-Path $_.folder 'summary.json') -Raw | ConvertFrom-Json).requests.list })
        $requests.Count | Should -BeGreaterThan 20
        $paths = @($requests | ForEach-Object { (($_ -split ' ')[1] -split '\?')[0] } | Select-Object -Unique)
        @($paths | Where-Object { $_ -notmatch '^/(beta|v1\.0)/(deviceManagement/roleScopeTags|groups/|deviceManagement/assignmentFilters/)' }) | Should -BeNullOrEmpty
        @($requests | Where-Object { $_ -notmatch '^GET ' }).Count | Should -Be 4
    }

    It 'D2 wrote the S12 description, D3 brought S11 back, both verified, idempotence NoChange after each write' {
        foreach ($index in 1, 3) {
            $summary = Get-Content -LiteralPath (Join-Path $script:Tag.steps[$index].folder 'summary.json') -Raw | ConvertFrom-Json
            $summary.idempotence.result | Should -Be 'NoChange'
            @($summary.write.items.validation) | Should -Be @('Verified')
        }
        $d3 = Get-Content -LiteralPath (Join-Path $script:Tag.steps[5].folder 'summary.json') -Raw | ConvertFrom-Json
        @($d3.rollback.items.status) | Should -Be @('RolledBack')
        @($d3.rollback.items.verification) | Should -Be @('Verified')
        $d5 = Get-Content -LiteralPath (Join-Path $script:Tag.steps[8].folder 'summary.json') -Raw | ConvertFrom-Json
        $d5.liveCheck.live | Should -Be 'Verified'
    }
}

Describe 'Shared offline preparation of the live tools and the campaign' {
    BeforeAll {
        $script:PrepConfig = Import-IbrConfiguration -ConfigPath $script:Config -TemplatePath (Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.config.json.template')
        $script:PrepCatalog = Import-IbrCatalog -Path (Join-Path $script:AppRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
        Reset-FakeTenant
        [IO.Directory]::CreateDirectory($script:RunRoot) | Out-Null
        function Invoke-Prep([hashtable]$Arguments) { Get-IbrLiveStepPreparation @Arguments -Catalog $script:PrepCatalog -Config $script:PrepConfig -RunRoot $script:RunRoot }
    }

    It 'restore: reads the selected type only, writes it only with -Execute' {
        $dry = Invoke-Prep @{ Tool = 'Restore'; BackupPath = $script:Backup; IncludeKey = @('ScopeTag|911'); PrerequisiteInventory = $script:Inventory }
        @($dry.Read.key) | Should -Be @('ScopeTag')
        @($dry.Write).Count | Should -Be 0
        @($dry.Scopes | Where-Object { $_ -like '*ReadWrite*' }) | Should -BeNullOrEmpty
        $write = Invoke-Prep @{ Tool = 'Restore'; BackupPath = $script:Backup; IncludeKey = @('ScopeTag|911'); Execute = $true }
        @($write.Scopes | Where-Object { $_ -like '*ReadWrite*' }) | Should -Be @('DeviceManagementRBAC.ReadWrite.All')
    }

    It 'refuses <Case>' -ForEach @(
        @{ Case = 'an encrypted archive'; Arguments = @{ Tool = 'Restore'; BackupPath = 'x.ibrenc' }; Expected = '*Encrypted archives*' }
        @{ Case = 'a missing inventory'; Arguments = @{ Tool = 'Restore'; BackupPath = 'x'; PrerequisiteInventory = 'C:\nope\inventory.json' }; Expected = '*inventory not found*' }
        @{ Case = 'a write that selects nothing'; Arguments = @{ Tool = 'Restore'; IncludeKey = @('ScopeTag|nope'); Execute = $true }; Expected = '*select no object*' }
        @{ Case = 'a run folder outside RunRoot'; Arguments = @{ Tool = 'Rollback'; RunFolder = 'TESTDRIVE' }; Expected = '*not under the configured RunRoot*' }
        @{ Case = 'a verification that writes'; Arguments = @{ Tool = 'Verify'; RunFolder = 'TESTDRIVE'; Execute = $true }; Expected = '*never writes*' }
    ) {
        if ($Arguments.Tool -eq 'Restore' -and -not $Arguments.ContainsKey('BackupPath')) { $Arguments.BackupPath = $script:Backup }
        if ($Arguments['RunFolder'] -eq 'TESTDRIVE') { $Arguments.RunFolder = [string]$TestDrive }
        { Invoke-Prep $Arguments } | Should -Throw $Expected
    }

    It 'is the only offline preparation: the three tools and the campaign call it, none opens a backup or a journal itself' {
        $folder = Join-Path $script:AppRoot 'Tools\LiveValidation'
        foreach ($name in @('SmartM365-IntuneBackupRecovery-LiveRestore.ps1', 'SmartM365-IntuneBackupRecovery-LiveRollback.ps1', 'SmartM365-IntuneBackupRecovery-LiveVerify.ps1', 'SmartM365.IntuneBackupRecovery.LiveCampaign.psm1')) {
            $text = Get-Content -LiteralPath (Join-Path $folder $name) -Raw
            $text | Should -Match 'Get-IbrLiveStepPreparation' -Because $name
            $text | Should -Not -Match 'Open-IbrBackupSource|Read-IbrRestoreJournal|Test-IbrLiveSourceAllowed|Get-IbrLiveInventoryType|Import-IbrMappingFile' -Because $name
        }
    }
}

Describe 'Expected writes with the id of a child item' {
    It 'matches the child id token to one path segment only, the rest exactly' {
        $base = 'PATCH /beta/deviceManagement/notificationMessageTemplates/t1'
        Test-IbrLiveWriteListMatch -Actual @("$base", "$base/localizedNotificationMessages/m1") -Expected @("$base/localizedNotificationMessages/<child id>", "$base") | Should -BeTrue
        Test-IbrLiveWriteListMatch -Actual @("$base/localizedNotificationMessages/m1/x") -Expected @("$base/localizedNotificationMessages/<child id>") | Should -BeFalse
        Test-IbrLiveWriteListMatch -Actual @('PATCH /beta/deviceManagement/notificationMessageTemplates/t2/localizedNotificationMessages/m1') -Expected @("$base/localizedNotificationMessages/<child id>") | Should -BeFalse -Because 'the parent id is exact'
        Test-IbrLiveWriteListMatch -Actual @("$base/localizedNotificationMessages/m1", "$base/localizedNotificationMessages/m2") -Expected @("$base/localizedNotificationMessages/<child id>") | Should -BeFalse -Because 'one expectation matches one write'
        Test-IbrLiveWriteListMatch -Actual @("$base") -Expected @("$base") | Should -BeTrue
        Test-IbrLiveWriteListMatch -Actual @() -Expected @() | Should -BeTrue
    }
}

Describe 'Live campaign: Notification template D1 to D5 in one session on the fake tenant' {
    BeforeAll {
        Reset-FakeTenant
        $path = '/beta/deviceManagement/notificationMessageTemplates'
        $script:TemplateWritten = '/deviceManagement/notificationMessageTemplates'
        $document = New-IbrLiveTypeCampaign -Name 'template' -Tenant 'test' -ConfirmTenant $script:TargetTenant -TypeKey NotificationMessageTemplate -SourceId 'a1b2c3d4-0011-4000-8000-1b7e57000105' -CollectionPath $path -CreateBackup $script:Backup -UpdateBackup $script:Backup12 -PrerequisiteInventory $script:Inventory -VerifyDelaySeconds 0 `
            -CreateChildWrite @("POST $path/<new id>/localizedNotificationMessages", "POST $path/<new id>/localizedNotificationMessages") `
            -UpdateChildWrite @("PATCH $path/{{targetId:d1}}/localizedNotificationMessages/<child id>")
        $script:Template = Invoke-Campaign (ConvertTo-IbrLiveCampaign -Document $document) -AllowWrite
    }

    It 'passes with one sign-in; the update and its rollback write the template and the changed message only' {
        $script:Template.status | Should -Be 'Passed' -Because (@($script:Template.problems) + @($script:Template.steps | ForEach-Object { $_.problems }) -join '; ')
        $script:Seams.Connects | Should -Be 1
        $writes = @(Get-WriteText)
        $writes.Count | Should -Be 8
        $writes[0] | Should -Be "POST $script:TemplateWritten"
        $id = ($writes[1] -split '/')[3]
        $writes[1] | Should -Be "POST $script:TemplateWritten/$id/localizedNotificationMessages"
        $writes[2] | Should -Be "POST $script:TemplateWritten/$id/localizedNotificationMessages"
        $writes[3] | Should -Be "PATCH $script:TemplateWritten/$id"
        $writes[4] | Should -Match ('^PATCH ' + [regex]::Escape("$script:TemplateWritten/$id/localizedNotificationMessages/") + '[^/]+$')
        $writes[5] | Should -Be "PATCH $script:TemplateWritten/$id"
        $writes[6] | Should -Be $writes[4] -Because 'the rollback writes back the same message'
        $writes[7] | Should -Be "DELETE $script:TemplateWritten/$id"
        # One message only, addressed by its id: Intune refuses locale in the update of a translation.
        $messages = @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'PATCH' -and $_.Path -like '*/localizedNotificationMessages/*' })
        @($messages.Path | Select-Object -Unique).Count | Should -Be 1
        @($messages | Where-Object { $_.Body.Contains('locale') }).Count | Should -Be 0
    }
}
# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCEPI3XtOzUMvh3
# j0p3LJW12Ih0cpl5kZKE1iKNgLu2CqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIGRXkzV50/fh4K17TzTMqRtDVqnOfDQ6/xGax4NVI+w3MA0GCSqG
# SIb3DQEBAQUABIIBgDwOHY3+HUeqyUOgRSvJfBq0v4tl7Pd5laC9UwoKpFyQI5uR
# Y9vTV8Yt5hvJtcj+ZBAT6i7fnb935G5LONEl9EybZokllRnkal/Fge1QwDRUnZsx
# cxWR1u3VVp+tnB64YRBOUSm5DP624OK2EkOKUMFRGFr8PV4Ufq3K2Jb6sc4TuEYs
# as+8ewy7N/5YiRsereCUp7L53tCyTeV5WgSuL+IbhdTg40LWrNhcWKmsnQ+eRYbq
# vU60QM9JlpisGmhS/mUG2H2F8XM0KuWmggGA7q297rOIv3/y5Szbz7qq/WhFRrTk
# z5FZEoMe7pB3MqKkMJ6gezEezU4FjQ/lPkJpADxXVcQ0wleqOxMlJVRRv2AJzBWR
# /CUqcLZmPbxmm9E9v/arKFMA18PBbORa8zIEdI0eNThLzPrMslH6B46EYYQ5v2PG
# bfU7peNGRRCUm3/P3nqgCG4M9W+wKs5Ggf9fuujGoWhQNH6sxw7f4EzOKJVtXmA7
# RTOXVn8f2RgzFmP2GaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTJaMC8GCSqGSIb3DQEJBDEiBCCOCajCGh64OptKL7+huAfN4/w+0FA2BEZii74b
# Ks1zkjANBgkqhkiG9w0BAQEFAASCAgBVPHh6iaUExvA0eFKH0awP37XwFHTABG/Z
# xJMRJsNMLEQUqxyPF/dGR2/d3C6/PXkufRfxwrMB8WePy/Rv95PuHLoMqxvaB2N9
# j9AyKIKXYPIEizHajtyXLP/evMUlqRec9N2fYF4TAsjbgepJ6Ano4dBhJh5s5MVB
# VUL59AE10tBm+sPR2U9/uF1PXMzisRlCNjWgp3NIdpfaxRUnpHkwPyVf+b6uwsWz
# UNs5XXstteXbj4xh/sKcsIcsVlAbRleQAiO+FULj7TTnRGG6GCYc0GQUBm4ahjpj
# vCA+ufh7ifykBTZ7FJB92GdWKfP4H/dNh/CP318GOaS9cI5W3sjOiH1IVqJJ6svR
# g06MWogq5wbDIJPELEcM9tweAjy6qK1SG+o+WS6XL4TrKT0ixIBm0ikIY/qYc3zc
# 6jLQwWMKgJ6wXj17LaJ8HfzNfZAwmhCLoijMnthkMi/o2Nra6m4llgjyeiPZ4t5O
# aO1nHvleXXkiecmWrJSQXIHm2deChzffD59bzukCEsjBWE74Xu+Xwzr9h84SlmLq
# OZ6OXJ3+g7kU4FIABWcUQ/LK9AIpYabxQLszxm/dVgjJ9mIA4AGlbTT5Fbfbzesu
# 9eTVLMB04UaRKp/ExOEGPrl6xs+EtcAK+KOpPyK5t/ikk1VlxMLMPQ3+imY/DxqH
# yHR9B7paSA==
# SIG # End signature block
