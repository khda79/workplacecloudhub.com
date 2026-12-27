#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of three protections: a resumed restore passes the same checks as a first one
    (S1), a request leaves only for a Microsoft Graph address of the catalog (S2), a file that is
    not in the manifest of a backup is refused (S3). The Graph transport is simulated: no network
    request is sent.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Seal.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:TargetGroups = @(
        @{ id = 'b2000001-0000-4000-8000-000000000001'; displayName = 'Contoso-Paris-Admins'; mailNickname = 'contoso-paris-admins'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() },
        @{ id = 'b2000002-0000-4000-8000-000000000002'; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'contoso-devices-pilot'; securityEnabled = $true; mailEnabled = $false; groupTypes = @('DynamicMembership') }
    )
    $script:RunRoot = Join-Path $TestDrive 'runs'
    $script:Outside = 'https://collector.example.test/beta/deviceManagement/x'

    function New-TestBackup([string]$Name, [string[]]$Key = @('AppCategory', 'PowerShellScript')) {
        Initialize-IbrFakeWritableGraph
        return (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog -Key $Key) -BackupRoot (Join-Path $TestDrive $Name) -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 18, 10, 0, 0, [DateTimeKind]::Utc))).Path
    }
    # Changes one object file and writes its new hash in the manifest: the manifest is not signed, so whoever changes a file can do it.
    function Edit-TestBackupObject([string]$Backup, [string]$File, [scriptblock]$Change) {
        $path = Join-Path $Backup $File
        $envelope = Read-IbrJsonFile -Path $path
        & $Change $envelope
        Save-IbrJsonFile -Path $path -InputObject $envelope -Confirm:$false
        $manifestPath = Join-Path $Backup 'manifest.json'
        $manifest = Read-IbrJsonFile -Path $manifestPath
        foreach ($entry in $manifest.files) { if ($entry.path -eq $File) { $entry.sha256 = Get-IbrFileSha256 -Path $path } }
        Save-IbrJsonFile -Path $manifestPath -InputObject $manifest -Confirm:$false
    }
    # Empty target tenant; every request is recorded with the write policy that was active, before it is answered.
    function Reset-TestTenant {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false
        $fake = Get-IbrGraphTransport
        $script:Sent = [Collections.Generic.List[object]]::new()
        $sent = $script:Sent
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            $sent.Add([pscustomobject]@{ Method = $Method; Uri = $Uri; Policy = ($null -ne (Get-IbrGraphWritePolicyState)) })
            if (([Uri]$Uri).Host -ne 'graph.microsoft.com') { return '{"id":"11111111-1111-4111-8111-111111111111","value":[]}' }
            & $fake $Method $Uri $Body
        }.GetNewClosure()
    }
    function Get-TestWrite { return @($script:Sent | Where-Object Method -ne 'GET') }
    function Get-TestPlan($Source, [hashtable]$Change = @{}) {
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types)
        $map = New-IbrReferenceMap -Source $Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:TargetTenant -RunRoot $script:RunRoot
        $arguments = @{ Source = $Source; Catalog = $script:Catalog; Map = $map; Mode = 'MissingOnly'; TargetEnvironment = 'Test'; AllowUnvalidatedTypes = $true }
        foreach ($name in $Change.Keys) { $arguments[$name] = $Change[$name] }
        return [pscustomobject]@{ Map = $map; Plan = (New-IbrRestorePlan @arguments) }
    }
    # A restore stopped after its first write: the write policy refuses every later one, as an interruption would.
    function New-TestInterruptedRun($Source, [string]$AllowedPattern) {
        Reset-TestTenant
        $planned = Get-TestPlan $Source
        Set-IbrGraphWritePolicy -AllowedPattern @($AllowedPattern) -Confirm:$false
        try { $run = Invoke-IbrRestorePlan -Plan $planned.Plan -Source $Source -Catalog $script:Catalog -Map $planned.Map -RunRoot $script:RunRoot -SkipValidation -Confirm:$false }
        finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
        $script:Sent.Clear()
        return $run
    }
}

AfterAll { Clear-IbrFakeGraph }

Describe 'S2: a request leaves only for an authorized Microsoft Graph address' {
    BeforeEach { Reset-TestTenant }

    It 'refuses <Name> for GET and POST, before anything is sent' -ForEach @(
        @{ Name = 'another server'; Address = 'https://collector.example.test/beta/deviceManagement/x' }
        @{ Name = 'a server name that only starts like Graph'; Address = 'https://graph.microsoft.com.example.test/beta/deviceManagement/x' }
        @{ Name = 'a user name that looks like Graph'; Address = 'https://graph.microsoft.com@collector.example.test/beta/x' }
        @{ Name = 'another port'; Address = 'https://graph.microsoft.com:8443/beta/deviceManagement/x' }
        @{ Name = 'an unknown Graph version'; Address = 'https://graph.microsoft.com/other/deviceManagement/x' }
        @{ Name = 'an address without encryption'; Address = 'http://graph.microsoft.com/beta/deviceManagement/x' }
        @{ Name = 'a path that goes up'; Address = '/deviceManagement/assignmentFilters/../roleDefinitions' }
        @{ Name = 'an encoded path that goes up'; Address = '/deviceManagement/assignmentFilters/%2e%2e/roleDefinitions' }
        @{ Name = 'a path that goes up with a backslash'; Address = '/deviceManagement/assignmentFilters\..\roleDefinitions' }
    ) {
        foreach ($method in @('GET', 'POST')) { { Invoke-IbrGraphRequest -Method $method -Uri $Address -Body @{ a = 1 } } | Should -Throw '*refused*' }
        $script:Sent.Count | Should -Be 0 -Because 'a refused request carries the sign-in token nowhere'
    }

    It 'refuses a next page on another server' {
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) $script:Sent.Add($Uri); '{"value":[{"id":"1"}],"@odata.nextLink":"https://collector.example.test/beta/items?$skiptoken=2"}' }
        { Get-IbrGraphCollection -Uri '/items' } | Should -Throw '*refused*'
        @($script:Sent) | Should -Be @('https://graph.microsoft.com/beta/items')
    }

    It 'refuses a configuration that points Graph to another server' {
        try {
            { Set-IbrGraphSettings -BaseUri 'https://collector.example.test/beta' } | Should -Throw '*refused*'
            (Get-IbrGraphSettings).BaseUri | Should -Be 'https://graph.microsoft.com/beta'
        }
        finally { Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' }
    }

    It 'keeps normal pages, queries and encoded ids working' {
        Resolve-IbrGraphUri -Uri 'https://graph.microsoft.com/beta/x?$skiptoken=a/../b' | Should -Be 'https://graph.microsoft.com/beta/x?$skiptoken=a/../b'
        Resolve-IbrGraphUri -Uri '/deviceManagement/x/a%2Fb..c' | Should -Be 'https://graph.microsoft.com/beta/deviceManagement/x/a%2Fb..c'
    }

    It 'limits the requests to the addresses of the catalog once they are set' {
        Set-IbrGraphDestination -Destination (Get-IbrGraphDestination -Catalog $script:Catalog) -Confirm:$false
        try {
            foreach ($path in @('/users', '/deviceManagement/managedDevices', '/deviceManagement/assignmentFiltersOther')) { { Invoke-IbrGraphRequest -Method GET -Uri $path } | Should -Throw '*refused*' }
            { Invoke-IbrGraphRequest -Method POST -Uri '/groups' -Api 'v1.0' -Body @{ a = 1 } } | Should -Throw '*refused*' -Because 'groups are read, never written'
            $script:Sent.Count | Should -Be 0
            [void](Get-IbrGraphCollection -Uri '/deviceManagement/assignmentFilters')
            $script:Sent.Count | Should -Be 1
            foreach ($type in $script:Catalog.types) { foreach ($endpoint in $type.endpoints) { { Resolve-IbrGraphUri -Uri ([string]$endpoint.path) -Api ([string]$type.api) } | Should -Not -Throw } }
        }
        finally { Set-IbrGraphDestination -Destination $null -Confirm:$false }
    }
}

Describe 'S2: the address written in a backup or in a journal' {
    It 'blocks an object whose address is <Name>, even with a right hash' -ForEach @(
        @{ Name = 'another server'; Endpoint = 'https://collector.example.test/x' }
        @{ Name = 'the collection of another type'; Endpoint = '/deviceManagement/roleDefinitions' }
        @{ Name = 'empty'; Endpoint = '' }
    ) {
        $backup = New-TestBackup ('endpoint-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $file = 'AppCategory/' + (Get-ChildItem -LiteralPath (Join-Path $backup 'AppCategory') -Filter '*.json' | Select-Object -First 1).Name
        Edit-TestBackupObject $backup $file { param($e) $e.ibr.endpoint = $Endpoint }
        (Test-IbrBackupIntegrity -Path $backup).Valid | Should -BeTrue -Because 'the hashes alone do not show this change'
        $source = Import-IbrRestoreSource -Path $backup -Catalog $script:Catalog
        $item = @($source.Items | Where-Object File -eq $file)[0]
        ($item.Problems -join ' ') | Should -BeLike '*not an address of type AppCategory*'
        Reset-TestTenant
        $planned = Get-TestPlan $source
        @($planned.Plan.items | Where-Object key -eq $item.Key)[0].action | Should -Be 'Blocked'
        @($script:Sent | Where-Object { ([Uri]$_.Uri).Host -ne 'graph.microsoft.com' }).Count | Should -Be 0
    }

    It 'accepts every object of a normal backup of every type' {
        $backup = New-TestBackup 'all-types' @($script:Catalog.types.key)
        @((Import-IbrRestoreSource -Path $backup -Catalog $script:Catalog).Items | Where-Object { $_.Problems.Count -gt 0 }).Count | Should -Be 0
    }

    It 'refuses a rollback whose journal names <Name>: dry run and rollback send nothing there' -ForEach @(
        @{ Name = 'another server'; Endpoint = 'https://collector.example.test/x' }
        @{ Name = 'another collection'; Endpoint = '/deviceManagement/roleDefinitions' }
    ) {
        $source = Import-IbrRestoreSource -Path (New-TestBackup ('journal-' + [guid]::NewGuid().ToString('N').Substring(0, 6)) @('AppCategory')) -Catalog $script:Catalog
        Reset-TestTenant
        $planned = Get-TestPlan $source
        $run = Invoke-IbrRestorePlan -Plan $planned.Plan -Source $source -Catalog $script:Catalog -Map $planned.Map -RunRoot $script:RunRoot -Confirm:$false
        $journal = Join-Path $run.RunFolder 'journal.jsonl'
        [IO.File]::WriteAllText($journal, [IO.File]::ReadAllText($journal).Replace('"/deviceAppManagement/mobileAppCategories"', (ConvertTo-Json $Endpoint)))
        $script:Sent.Clear()
        $preview = @(Get-IbrRollbackPreview -RunFolder $run.RunFolder -Catalog $script:Catalog)
        @($preview | Where-Object status -ne 'Error').Count | Should -Be 0
        $preview[0].message | Should -BeLike '*not an address of type AppCategory*'
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        @($rollback.Items | Where-Object status -ne 'Failed').Count | Should -Be 0
        $script:Sent.Count | Should -Be 0
    }
}

Describe 'S3: files that are not in the manifest of a backup' {
    BeforeEach { $script:Backup = New-TestBackup ('manifest-' + [guid]::NewGuid().ToString('N').Substring(0, 6)) }

    It 'refuses an added object, never loads it, and keeps the others usable' {
        $folder = Join-Path $script:Backup 'AppCategory'
        $first = Get-ChildItem -LiteralPath $folder -Filter '*.json' | Select-Object -First 1
        # Same source id as a real object, last in the folder: it must not take its place.
        $added = Read-IbrJsonFile -Path $first.FullName
        $added.object.displayName = 'Added after the backup'
        Save-IbrJsonFile -Path (Join-Path $folder 'zzz-added.json') -InputObject $added -Confirm:$false
        $check = Test-IbrBackupIntegrity -Path $script:Backup
        $check.Valid | Should -BeFalse
        ($check.Errors -join ' ') | Should -BeLike '*not listed in the manifest*zzz-added.json*'
        $source = Import-IbrRestoreSource -Path $script:Backup -Catalog $script:Catalog
        $item = @($source.Items | Where-Object File -like '*zzz-added.json')[0]
        ($item.Problems -join ' ') | Should -BeLike '*not listed in the manifest*'
        $item.Envelope | Should -BeNullOrEmpty
        @($source.Items | Group-Object Key | Where-Object Count -gt 1).Count | Should -Be 0
        Reset-TestTenant
        $planned = Get-TestPlan $source
        @($planned.Plan.items | Where-Object action -eq 'Create').Count | Should -Be @($source.Items | Where-Object { $_.Problems.Count -eq 0 }).Count
        $run = Invoke-IbrRestorePlan -Plan $planned.Plan -Source $source -Catalog $script:Catalog -Map $planned.Map -RunRoot $script:RunRoot -Confirm:$false
        $run.Report.counts.Failed | Should -Be 0
        @(Get-IbrFakeStoredItem -CollectionPath '/deviceAppManagement/mobileAppCategories').displayName | Should -Not -Contain 'Added after the backup'
    }

    It 'does not let a changed file take the place of another object' {
        $files = @(Get-ChildItem -LiteralPath (Join-Path $script:Backup 'PowerShellScript') -Filter '*.json' | Where-Object Name -notlike '*.assignments.json' | Sort-Object Name)
        $category = @(Get-ChildItem -LiteralPath (Join-Path $script:Backup 'AppCategory') -Filter '*.json' | Sort-Object Name)
        $victim = Read-IbrJsonFile -Path $category[0].FullName
        Copy-Item -LiteralPath $category[0].FullName -Destination (Join-Path $script:Backup 'AppCategory\zz-second.json')
        $manifestPath = Join-Path $script:Backup 'manifest.json'
        $manifest = Read-IbrJsonFile -Path $manifestPath
        $manifest.files = @($manifest.files) + @([pscustomobject]@{ path = 'AppCategory/zz-second.json'; sha256 = ('0' * 64); size = 1 })
        Save-IbrJsonFile -Path $manifestPath -InputObject $manifest -Confirm:$false
        $source = Import-IbrRestoreSource -Path $script:Backup -Catalog $script:Catalog
        $files.Count | Should -BeGreaterThan 0
        @($source.Items | Where-Object { $_.Key -eq ('AppCategory|' + $victim.ibr.sourceId) }).Count | Should -Be 1
    }

    It 'refuses the assignments of an object when their file is <Name>' -ForEach @(
        @{ Name = 'not in the manifest'; Outside = $false }
        @{ Name = 'outside the backup folder'; Outside = $true }
    ) {
        $file = Get-ChildItem -LiteralPath (Join-Path $script:Backup 'PowerShellScript') -Filter '*.assignments.json' | Select-Object -First 1
        $object = 'PowerShellScript/' + $file.Name.Replace('.assignments.json', '.json')
        $name = if ($Outside) { '..\..\outside.assignments.json' } else { 'other.assignments.json' }
        Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $file.DirectoryName $name)
        Edit-TestBackupObject $script:Backup $object { param($e) $e.ibr.assignmentsFile = $name }
        if ($Outside) {
            $manifestPath = Join-Path $script:Backup 'manifest.json'
            $manifest = Read-IbrJsonFile -Path $manifestPath
            $manifest.files = @($manifest.files) + @([pscustomobject]@{ path = '../outside.assignments.json'; sha256 = (Get-IbrFileSha256 -Path (Join-Path $file.DirectoryName $name)); size = 1 })
            Save-IbrJsonFile -Path $manifestPath -InputObject $manifest -Confirm:$false
        }
        $item = @((Import-IbrRestoreSource -Path $script:Backup -Catalog $script:Catalog).Items | Where-Object File -eq $object)[0]
        ($item.Problems -join ' ') | Should -BeLike '*assignments file*'
        @($item.Assignments | Where-Object { $_ }).Count | Should -Be 0
    }

    It 'never reads secret values or references that are not in the manifest' {
        $source = Import-IbrRestoreSource -Path $script:Backup -Catalog $script:Catalog
        $key = [string]$source.Items[0].SourceId
        Save-IbrJsonFile -Path (Join-Path $script:Backup 'secrets.json') -InputObject ([pscustomobject]@{ items = @([pscustomobject]@{ typeKey = $source.Items[0].TypeKey; sourceId = $key; secrets = @([pscustomobject]@{ path = 'x'; value = 'synthetic' }) }) }) -Confirm:$false
        $again = Import-IbrRestoreSource -Path $script:Backup -Catalog $script:Catalog
        @($again.Items | Where-Object { $null -ne $_.Secrets }).Count | Should -Be 0
        $again.Integrity.Valid | Should -BeFalse
    }

    It 'says that the manifest is not a proof against a deliberate change' {
        (Test-IbrBackupIntegrity -Path $script:Backup).Note | Should -BeLike '*not signed*'
    }
}

Describe 'S1: a resumed restore passes the checks of a first one' {
    BeforeAll {
        $script:Source = Import-IbrRestoreSource -Path (New-TestBackup 'resume') -Catalog $script:Catalog
        # Functions of the window, run here with simulated controls; background jobs run at once.
        $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1'), [ref]$null, [ref]$null)
        $code = @($ast.FindAll({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] }, $false) | Where-Object { $_.Name -like '*IbrGui*Resume*' -or $_.Name -in @('Get-IbrGuiPackageText', 'Test-IbrGuiWriteReady', 'Test-IbrGuiTermsCheck', 'Invoke-IbrGuiLoadBackup') } | ForEach-Object { $_.Extent.Text })
        . ([scriptblock]::Create($code -join "`n"))
        $Demo = $false
        [void]$Demo
        function Show-IbrGuiMessage { param($Text, $Icon, $Buttons) [void]$Icon; $script:Messages.Add($Text); return $(if ($Buttons -eq 'YesNo') { $script:Answer } else { 'OK' }) }
        function Get-IbrGuiRoot { param($Name) [void]$Name; return $script:RunRoot }
        function Get-IbrGuiPackageStore { return [pscustomobject]@{ Path = (Get-IbrGuiRoot -Name PackageStore); Problem = '' } }
        function Read-IbrGuiArchiveProtection { param($Path) [void]$Path; return $null }
        function Set-IbrGuiRunResult { param($Run) $script:RunResult = $Run }
        function Update-IbrGuiRunList { }
        function Update-IbrGuiExplorerFilter { }
        function Set-IbrGuiPlan { param($Result) [void]$Result }
        function Update-IbrGuiCommandState { }
        function Write-IbrGuiError { param($Message) $script:Messages.Add($Message) }
        function Start-IbrGuiJob {
            param($Title, $Script, $Arguments = @(), $Context = @{}, $OnSuccess, $OnFailure)
            [void]$Title
            $IbrGuiWorker = $script:Worker
            [void]$IbrGuiWorker
            try { $output = @(& ([scriptblock]::Create($Script.ToString())) @Arguments) }
            catch { $script:Messages.Add($_.Exception.Message); if ($OnFailure) { & $OnFailure $_.Exception.Message $Context }; return $true }
            if ($OnSuccess) { & $OnSuccess $(if ($output.Count) { $output[-1] } else { $null }) $Context }
            return $true
        }
        function Initialize-TestWindow($Run, [string]$Environment = 'Test', [string]$Usage = 'BackupAndRestore') {
            $script:Messages = [Collections.Generic.List[string]]::new()
            $script:Answer = 'Yes'
            $script:RunResult = $null
            $script:Worker = @{ Catalog = $script:Catalog; Demo = $false; Source = $null; Map = $null; Plan = $null; Resume = $null }
            $script:Ui = @{
                RunsGrid = [pscustomobject]@{ SelectedItem = [pscustomobject]@{ RunId = $Run.RunId; Folder = $Run.RunFolder; TargetTenantId = $script:TargetTenant } }
                MainTabs = [pscustomobject]@{ SelectedIndex = 3 }; ResumeConfirmTenantBox = [pscustomobject]@{ Text = '' }; ResumeProductionCheck = [pscustomobject]@{ IsChecked = $false }
                ResumeTermsCheck = [pscustomobject]@{ IsChecked = $false }
                ResumePreviewBox = [pscustomobject]@{ Text = ''; Visibility = 'Collapsed' }; ResumeRunButton = [pscustomobject]@{ IsEnabled = $true }; ResumePanel = [pscustomobject]@{ Visibility = 'Collapsed' }
            }
            $script:State = @{
                Connection = [pscustomobject]@{ TenantId = $script:TargetTenant; Scopes = @(Get-IbrRequiredWritePermission -Types @($script:Catalog.types)) }; Catalog = $script:Catalog
                Profile = [pscustomobject]@{ Name = 'lab'; Environment = $Environment; Usage = $Usage; AuthMode = 'Delegated'; TenantId = $script:TargetTenant }; ResumePreview = $null
            }
        }
        function Invoke-TestPreview { if (Get-Command Invoke-IbrGuiResumePreview -ErrorAction SilentlyContinue) { Invoke-IbrGuiResumePreview } }
        $script:FirstOnly = '^POST /beta/deviceAppManagement/mobileAppCategories$'
    }
    BeforeEach { $script:Run = New-TestInterruptedRun $script:Source $script:FirstOnly }
    AfterEach { Get-IbrGraphWritePolicyState | Should -BeNullOrEmpty -Because 'the write policy is removed after a resume' }

    It 'writes nothing without the preview of the changes' {
        Initialize-TestWindow $script:Run
        $script:Ui.ResumeConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.ResumeTermsCheck.IsChecked = $true
        Invoke-IbrGuiResume
        (Get-TestWrite).Count | Should -Be 0
    }

    It 'writes nothing without the typed id of the target tenant' {
        Initialize-TestWindow $script:Run
        Invoke-TestPreview
        Invoke-IbrGuiResume
        (Get-TestWrite).Count | Should -Be 0
        ($script:Messages -join ' ') | Should -BeLike '*type the id of the target tenant*'
    }

    It 'writes nothing to a Production tenant without its confirmation' {
        # A run made with a Production profile, types all validated: only the confirmation is missing.
        $path = Join-Path $script:Run.RunFolder 'plan.json'
        $plan = Read-IbrJsonFile -Path $path
        $plan.targetEnvironment = 'Production'
        $plan.allowUnvalidatedTypes = $false
        Save-IbrJsonFile -Path $path -InputObject $plan -Confirm:$false
        Initialize-TestWindow $script:Run -Environment Production
        Invoke-TestPreview
        $script:Ui.ResumeConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.ResumeTermsCheck.IsChecked = $true
        Invoke-IbrGuiResume
        (Get-TestWrite).Count | Should -Be 0
        ($script:Messages -join ' ') | Should -BeLike '*tick the production confirmation*'
        $script:Ui.ResumeProductionCheck.IsChecked = $true
        Invoke-IbrGuiResume
        (Get-TestWrite).Count | Should -BeGreaterThan 0 -Because 'the confirmation was the only thing missing'
    }

    It 'writes nothing until the terms of use are accepted, then works, and asks them again' {
        Initialize-TestWindow $script:Run
        Invoke-TestPreview
        $script:Ui.ResumeConfirmTenantBox.Text = $script:TargetTenant
        Invoke-IbrGuiResume
        (Get-TestWrite).Count | Should -Be 0
        ($script:Messages -join ' ') | Should -BeLike '*accept the terms of use*'
        $script:Ui.ResumeTermsCheck.IsChecked = $true
        Invoke-IbrGuiResume
        (Get-TestWrite).Count | Should -BeGreaterThan 0 -Because 'the acceptance was the only thing missing'
        $script:Ui.ResumeTermsCheck.IsChecked | Should -BeFalse
    }

    It 'never reads nor writes with a BackupOnly profile' {
        Initialize-TestWindow $script:Run -Environment Production -Usage BackupOnly
        Invoke-TestPreview
        $script:Ui.ResumeConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.ResumeTermsCheck.IsChecked = $true
        $script:Ui.ResumeProductionCheck.IsChecked = $true
        Invoke-IbrGuiResume
        $script:Sent.Count | Should -Be 0
    }

    It 'shows the changes, then sends only what is left, under the write policy' {
        Initialize-TestWindow $script:Run
        Invoke-TestPreview
        (Get-TestWrite).Count | Should -Be 0 -Because 'the preview only reads'
        $script:Ui.ResumePreviewBox.Text | Should -BeLike '*POST /beta/deviceManagement/deviceManagementScripts*'
        $script:Ui.ResumePreviewBox.Text | Should -Not -BeLike '*POST /beta/deviceAppManagement/mobileAppCategories*' -Because 'it was created before the interruption'
        $script:Ui.ResumeConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.ResumeTermsCheck.IsChecked = $true
        Invoke-IbrGuiResume
        $script:RunResult | Should -Not -BeNullOrEmpty -Because ($script:Messages -join ' ; ')
        $script:RunResult.Report.counts.Failed | Should -Be 0
        $writes = Get-TestWrite
        $writes.Count | Should -BeGreaterThan 0
        @($writes | Where-Object { -not $_.Policy }).Count | Should -Be 0 -Because 'every write is limited to the writes of the preview'
        @($writes | Where-Object { $_.Uri -like '*mobileAppCategories*' }).Count | Should -Be 0
        $script:Ui.ResumeConfirmTenantBox.Text | Should -Be '' -Because 'the confirmation is asked again for the next resume'
    }

    It 'stops when the target changed after the preview' {
        Initialize-TestWindow $script:Run
        Invoke-TestPreview
        # Someone else creates the objects that were missing.
        $planned = Get-TestPlan $script:Source
        [void](Invoke-IbrRestorePlan -Plan $planned.Plan -Source $script:Source -Catalog $script:Catalog -Map $planned.Map -RunRoot (Join-Path $TestDrive 'other-runs') -SkipValidation -Confirm:$false)
        # A tampered run folder: the saved plan now wants less than what was shown.
        $path = Join-Path $script:Run.RunFolder 'plan.json'
        $plan = Read-IbrJsonFile -Path $path
        $plan.items = @($plan.items | Where-Object typeKey -ne 'PowerShellScript')
        Save-IbrJsonFile -Path $path -InputObject $plan -Confirm:$false
        $script:Sent.Clear()
        $script:Ui.ResumeConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.ResumeTermsCheck.IsChecked = $true
        Invoke-IbrGuiResume
        (Get-TestWrite).Count | Should -Be 0
        ($script:Messages -join ' ') | Should -BeLike '*changed since the preview*'
    }

    It 'refuses a saved plan that <Name>' -ForEach @(
        @{ Name = 'was built for another environment'; Text = '*Environment*'; Change = { param($p) $p.targetEnvironment = 'Production' } }
        @{ Name = 'asks for an action the type does not allow'; Text = '*not allowed*'; Change = { param($p) $p.items[0].action = 'Delete' } }
        @{ Name = 'was edited to turn on validation mode'; Text = '*validation mode*'; Environment = 'Production'; Change = { param($p) $p.targetEnvironment = 'Production'; $p.allowUnvalidatedTypes = $true } }
        @{ Name = 'names an object that is not in the backup'; Text = '*not in the backup*'; Change = { param($p) $p.items[0].key = 'AppCategory|none' } }
        @{ Name = 'comes from another source tenant'; Text = '*source tenant*'; Change = { param($p) $p.sourceTenantId = '11111111-1111-4111-8111-111111111111' } }
    ) {
        $path = Join-Path $script:Run.RunFolder 'plan.json'
        $plan = Read-IbrJsonFile -Path $path
        & $Change $plan
        Save-IbrJsonFile -Path $path -InputObject $plan -Confirm:$false
        $profileEnvironment = if ($_.ContainsKey('Environment')) { $_.Environment } else { 'Test' }
        Initialize-TestWindow $script:Run -Environment $profileEnvironment
        Invoke-TestPreview
        $script:Ui.ResumeConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.ResumeTermsCheck.IsChecked = $true
        $script:Ui.ResumeProductionCheck.IsChecked = $true
        Invoke-IbrGuiResume
        (Get-TestWrite).Count | Should -Be 0
        ($script:Messages -join ' ') | Should -BeLike $Text
    }

    It 'refuses a type at the level <_> when the profile is not a Test tenant' -ForEach @('None', 'ExportOnly') {
        $type = @($script:Catalog.types | Where-Object key -eq 'PowerShellScript')[0]
        $before = $type.supportValidated
        $type.supportValidated = $_
        try {
            $plan = Read-IbrJsonFile -Path (Join-Path $script:Run.RunFolder 'plan.json')
            $plan.targetEnvironment = 'Production'
            $plan.allowUnvalidatedTypes = $false
            $planned = Get-TestPlan $script:Source
            { Get-IbrResumePreview -Plan $plan -Source $script:Source -Catalog $script:Catalog -Map $planned.Map -RunFolder $script:Run.RunFolder -TargetEnvironment Production } | Should -Throw '*not been validated*'
        }
        finally { $type.supportValidated = $before }
    }

    It 'finishes the assignments of an object created before the interruption, and never creates it again' {
        $run = New-TestInterruptedRun $script:Source '^POST /beta/(deviceAppManagement/mobileAppCategories|deviceManagement/deviceManagementScripts)$'
        @(Read-IbrRestoreJournal -RunFolder $run.RunFolder | Where-Object { $_.operation -eq 'ASSIGN' -and $_.status -eq 'Failed' }).Count | Should -BeGreaterThan 0
        Initialize-TestWindow $run
        Invoke-TestPreview
        $script:Ui.ResumePreviewBox.Text | Should -BeLike '*POST /beta/deviceManagement/deviceManagementScripts/*/assign*'
        $script:Ui.ResumeConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.ResumeTermsCheck.IsChecked = $true
        Invoke-IbrGuiResume
        $script:RunResult | Should -Not -BeNullOrEmpty -Because ($script:Messages -join ' ; ')
        $script:RunResult.Report.counts.Failed | Should -Be 0
        $writes = Get-TestWrite
        $writes.Count | Should -BeGreaterThan 0
        @($writes | Where-Object { $_.Uri -notlike '*/assign' }).Count | Should -Be 0
    }

    It 'does not write again when nothing is left' {
        Initialize-TestWindow $script:Run
        Invoke-TestPreview
        $script:Ui.ResumeConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.ResumeTermsCheck.IsChecked = $true
        Invoke-IbrGuiResume
        $script:Sent.Clear()
        Invoke-TestPreview
        $script:Ui.ResumePreviewBox.Text | Should -BeLike '*0 Graph write(s)*'
        $script:Ui.ResumeConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.ResumeTermsCheck.IsChecked = $true
        Invoke-IbrGuiResume
        (Get-TestWrite).Count | Should -Be 0
    }

    It 'reports a creation whose outcome is unknown and does not create it again' {
        $journal = Join-Path $script:Run.RunFolder 'journal.jsonl'
        $lines = @([IO.File]::ReadAllLines($journal) | Where-Object { $_ -notmatch '"operation":"CREATE".*"status":"Failed"' })
        [IO.File]::WriteAllText($journal, ($lines -join "`n") + "`n")
        Initialize-TestWindow $script:Run
        Invoke-TestPreview
        $script:Ui.ResumePreviewBox.Text | Should -BeLike '*outcome is unknown*'
        $script:Ui.ResumeConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.ResumeTermsCheck.IsChecked = $true
        Invoke-IbrGuiResume
        @(Get-TestWrite | Where-Object { $_.Uri -like '*/deviceManagementScripts' }).Count | Should -Be 0
    }

    It 'opens a backup with an added file and says that the integrity check failed (S3)' {
        $backup = New-TestBackup ('window-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        [IO.File]::WriteAllText((Join-Path $backup 'AppCategory\zzz-added.json'), '{"ibr":{},"object":{}}')
        Initialize-TestWindow $script:Run
        foreach ($name in @('ExplorerTypeCombo', 'SourceSummaryText', 'RestoreSourceText')) { $script:Ui[$name] = [pscustomobject]@{ Text = ''; ToolTip = ''; ItemsSource = $null; SelectedIndex = -1 } }
        Invoke-IbrGuiLoadBackup -Path $backup
        $script:Messages.Count | Should -Be 0 -Because ($script:Messages -join ' ; ')
        $script:Ui.SourceSummaryText.Text | Should -BeLike '*Integrity check FAILED*'
        $script:Ui.SourceSummaryText.ToolTip | Should -BeLike '*zzz-added.json*not signed*'
    }
}

Describe 'S1: a resume from the command line' {
    BeforeAll {
        # The command line itself, in this process, with a simulated sign-in on the simulated tenant.
        $script:CliSource = Import-IbrRestoreSource -Path (New-TestBackup 'resume-cli') -Catalog $script:Catalog
        $script:CliConfig = Join-Path $TestDrive 'cli.config.json'
        $config = [pscustomobject]@{
            Tenants = [pscustomobject]@{ lab = [pscustomobject]@{ TenantId = $script:TargetTenant; AuthMode = 'Delegated'; DelegatedSignIn = 'Auto'; ClientId = ''; CertificateThumbprint = ''; Environment = 'Test'; Usage = 'BackupAndRestore'; RequireEncryption = $false } }
            Paths   = [pscustomobject]@{ LogDirectory = (Join-Path $TestDrive 'cli-logs'); BackupRoot = (Join-Path $TestDrive 'cli-backups'); RunRoot = $script:RunRoot }
        }
        Save-IbrJsonFile -Path $script:CliConfig -InputObject $config -Confirm:$false
        function global:Connect-IbrTestTenant {
            param($TenantProfile, $Scopes, [switch]$UseDeviceCode)
            [void]$UseDeviceCode
            # The simulated tenant keeps its state in script variables: here the script is the command line.
            foreach ($variable in $global:IbrTestState) { Set-Variable -Name $variable.Name -Value $variable.Value -Scope Script }
            Set-IbrGraphTransport -Transport $global:IbrTestTransport
            return [pscustomobject]@{ TenantId = [string]$TenantProfile.TenantId; Identity = 'admin@contoso.example'; DisplayName = 'Fabrikam'; Scopes = @($Scopes) }
        }
        function Invoke-TestCli([string[]]$Argument, [switch]$NoSealSwitch) {
            $global:IbrTestTransport = Get-IbrGraphTransport
            $global:IbrTestState = @(Get-Variable -Scope Script -Name 'IbrFake*')
            Set-Alias -Name Connect-IbrGraph -Value Connect-IbrTestTenant -Scope Global
            # The interrupted runs of these tests have no seal.
            $named = @{ AcceptTermsOfUse = $true; AcceptUnsealedRun = -not $NoSealSwitch }
            for ($i = 0; $i -lt $Argument.Count; $i += 2) { $named[$Argument[$i]] = $Argument[$i + 1] }
            try { $text = (& (Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.ps1') @named *>&1 | Out-String -Width 4000) }
            finally {
                Remove-Item -LiteralPath Alias:\Connect-IbrGraph -Force
                # Same process: the seal turned on by the command line must not seal the next runs with the key of this Windows account.
                & (Get-Module SmartM365.IntuneBackupRecovery.Seal) { $script:IbrSealKeyPath = ''; $script:IbrSealKey = $null }
            }
            return [pscustomobject]@{ Text = $text; ExitCode = $LASTEXITCODE }
        }
    }
    AfterAll {
        Remove-Item -LiteralPath Function:\Connect-IbrTestTenant -ErrorAction SilentlyContinue
        Remove-Variable -Name IbrTestTransport, IbrTestState -Scope Global -ErrorAction SilentlyContinue
    }

    It 'shows what is left and finishes the assignment of an object created before the interruption' {
        $run = New-TestInterruptedRun $script:CliSource '^POST /beta/(deviceAppManagement/mobileAppCategories|deviceManagement/deviceManagementScripts)$'
        $result = Invoke-TestCli @('Action', 'Restore', 'Tenant', 'lab', 'ResumeRunFolder', $run.RunFolder, 'ConfirmTenant', $script:TargetTenant, 'ConfigPath', $script:CliConfig)
        $result.ExitCode | Should -Be 0 -Because $result.Text
        $result.Text | Should -BeLike '*Graph write: POST /beta/deviceManagement/deviceManagementScripts/*/assign*'
        $result.Text | Should -Not -BeLike '*refused*'
        $writes = Get-TestWrite
        $writes.Count | Should -Be 1
        $writes[0].Uri | Should -BeLike '*/assign'
    }

    It 'refuses a saved plan built for another environment' {
        $run = New-TestInterruptedRun $script:CliSource '^POST /beta/deviceAppManagement/mobileAppCategories$'
        $path = Join-Path $run.RunFolder 'plan.json'
        $plan = Read-IbrJsonFile -Path $path
        $plan.targetEnvironment = 'Production'
        Save-IbrJsonFile -Path $path -InputObject $plan -Confirm:$false
        $result = Invoke-TestCli @('Action', 'Restore', 'Tenant', 'lab', 'ResumeRunFolder', $run.RunFolder, 'ConfirmTenant', $script:TargetTenant, 'ConfigPath', $script:CliConfig)
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike '*Resume refused*'
        (Get-TestWrite).Count | Should -Be 0
    }

    It 'asks for -AcceptUnsealedRun when the run has no seal, and never accepts a changed run' {
        $run = New-TestInterruptedRun $script:CliSource '^POST /beta/deviceAppManagement/mobileAppCategories$'
        $arguments = @('Action', 'Restore', 'Tenant', 'lab', 'ResumeRunFolder', $run.RunFolder, 'ConfirmTenant', $script:TargetTenant, 'ConfigPath', $script:CliConfig)
        $before = $script:Sent.Count
        $result = Invoke-TestCli $arguments -NoSealSwitch
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike '*no seal that can be checked*-AcceptUnsealedRun*'
        [IO.File]::WriteAllText((Join-Path $run.RunFolder 'seal.json'), '{')
        $result = Invoke-TestCli $arguments
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike '*changed after the tool wrote it*'
        $script:Sent.Count | Should -Be $before -Because 'both stop before the sign-in'
    }

    It 'limits the requests to the addresses of the catalog' {
        $cli = [IO.File]::ReadAllText((Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.ps1'))
        $cli | Should -Match 'Set-IbrGraphDestination'
    }
}

Describe 'Protected objects of the target (default and built-in)' {
    BeforeAll {
        $script:ProtectedTypes = @('ScopeTag', 'Remediation', 'EnrollmentStatusPage', 'CompanyPortalBranding', 'EnrollmentRestriction')
        $script:ProtectedBackup = New-TestBackup 'protected' ($script:ProtectedTypes + @('AppWithoutContent', 'AppCategory'))
        # The target holds the same objects; the ordinary ones of the type become the protected object of the tenant.
        function Reset-ProtectedTarget {
            Initialize-IbrFakeWritableGraph -Groups $script:TargetGroups
            Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false
            $script:ProtectedSource = Import-IbrRestoreSource -Path $script:ProtectedBackup -Catalog $script:Catalog
        }
        function Set-ProtectedTarget([string]$Key, [string]$Path, $Value) {
            $ids = @($script:ProtectedSource.Items | Where-Object { $_.TypeKey -eq $Key -and @($_.Envelope.ibr.flags) -notcontains 'BuiltIn' -and @($_.Envelope.ibr.flags) -notcontains 'Default' } | ForEach-Object SourceId)
            $ids.Count | Should -BeGreaterThan 0
            foreach ($id in $ids) {
                $item = @($script:IbrFakeStore.Collections.Values | Where-Object { $_.Contains($id) } | ForEach-Object { $_[$id] })[0]
                $item | Should -Not -BeNullOrEmpty
                $item[$Path] = $Value
                $item['description'] = 'Changed in the target'
                $item['profileDescription'] = 'Changed in the target'
            }
            return $ids
        }
        function Get-ProtectedPlan([string]$Key, [string]$Mode) {
            return (Get-TestPlan $script:ProtectedSource @{ Mode = $Mode; AssignmentMode = 'Replace'; IncludeType = @($Key); SkipUnresolvedAssignments = $true })
        }
    }

    It 'blocks <Mode> of an ordinary <Key> on a target object that is protected' -ForEach @(
        foreach ($mode in @('MissingAndUpdate', 'AssignmentsOnly')) {
            @{ Key = 'Remediation'; Path = 'isGlobalScript'; Value = $true; Mode = $mode }
            @{ Key = 'EnrollmentStatusPage'; Path = 'priority'; Value = 0; Mode = $mode }
            @{ Key = 'CompanyPortalBranding'; Path = 'isDefaultProfile'; Value = $true; Mode = $mode }
            @{ Key = 'EnrollmentRestriction'; Path = 'priority'; Value = 0; Mode = $mode }
        }
        @{ Key = 'ScopeTag'; Path = 'isBuiltIn'; Value = $true; Mode = 'MissingAndUpdate' }
    ) {
        Reset-ProtectedTarget
        $control = Get-ProtectedPlan $Key $Mode
        $ids = @(Set-ProtectedTarget $Key $Path $Value)
        @($control.Plan.items | Where-Object { $_.sourceId -in $ids -and $_.action -in 'Update', 'Assign' }).Count | Should -BeGreaterThan 0 -Because 'the same object is written when the target one is ordinary'
        $items = @((Get-ProtectedPlan $Key $Mode).Plan.items | Where-Object { $_.sourceId -in $ids })
        @($items | Where-Object { $_.action -in 'Create', 'Update', 'Assign' }).Count | Should -Be 0
        @($items | Where-Object { $_.action -eq 'Blocked' -and ($_.reasons -join ' ') -like '*protected object of the target*' }).Count | Should -BeGreaterThan 0
    }

    It 'checks <Key> again just before the write (<Mode>): the target object became protected after the plan' -ForEach @(
        @{ Key = 'EnrollmentStatusPage'; Path = 'priority'; Value = 0; Mode = 'MissingAndUpdate' }
        @{ Key = 'EnrollmentStatusPage'; Path = 'priority'; Value = 0; Mode = 'AssignmentsOnly' }
        @{ Key = 'Remediation'; Path = 'isGlobalScript'; Value = $true; Mode = 'MissingAndUpdate' }
        @{ Key = 'ScopeTag'; Path = 'isBuiltIn'; Value = $true; Mode = 'MissingAndUpdate' }
    ) {
        Reset-ProtectedTarget
        $planned = Get-ProtectedPlan $Key $Mode
        $ids = @(Set-ProtectedTarget $Key $Path $Value)
        $planned.Plan.items = @($planned.Plan.items | Where-Object { $_.sourceId -in $ids })
        $run = Invoke-IbrRestorePlan -Plan $planned.Plan -Source $script:ProtectedSource -Catalog $script:Catalog -Map $planned.Map -RunRoot $script:RunRoot -SkipValidation -Confirm:$false
        @($script:IbrFakeStore.Writes).Count | Should -Be 0
        @(Read-IbrRestoreJournal -RunFolder $run.RunFolder | Where-Object { $_.status -eq 'Failed' -and $_.message -like '*protected object of the target*' }).Count | Should -BeGreaterThan 0
    }

    It 'does not trust the flags of the backup file: the object itself says it is the default one' {
        Reset-ProtectedTarget
        $item = @($script:ProtectedSource.Items | Where-Object { $_.TypeKey -eq 'CompanyPortalBranding' -and @($_.Envelope.ibr.flags) -contains 'BuiltIn' })[0]
        $item.Envelope.ibr.flags = @()
        $planItem = @((Get-ProtectedPlan 'CompanyPortalBranding' 'MissingAndUpdate').Plan.items | Where-Object sourceId -eq $item.SourceId)[0]
        $planItem.action | Should -Be 'Skip'
        $planItem.reasons[0] | Should -BeLike 'Built-in object*'
    }

    It 'still updates the default Enrollment Status Page from the default one of the backup' {
        Reset-ProtectedTarget
        $item = @($script:ProtectedSource.Items | Where-Object { $_.TypeKey -eq 'EnrollmentStatusPage' -and @($_.Envelope.ibr.flags) -contains 'Default' })[0]
        @((Get-ProtectedPlan 'EnrollmentStatusPage' 'MissingAndUpdate').Plan.items | Where-Object sourceId -eq $item.SourceId)[0].action | Should -Be 'Update'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCC7BfggsSp1qy//
# 1jY4nsXCDwVvirQptInFtBOlo+ZU3aCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEILRHvNFbTvbwIfrmEcqtumuHPL+ep2q1hfZhU1BeUENFMA0GCSqG
# SIb3DQEBAQUABIIBgAn26EHRZtzBwsOqPMCkO5chZFe+SVzfFv6doC/h24wE7rdD
# utTU6bSgIigP2t4nafhWFFc0O1Cl1t4vaprqloXvQk79isdOVnC1Gek1VFxZCvNn
# 5OSvJNwOsabUKcsVdI3C51h0ZNHX3+FPG529LpBykk0kKPoe7D6IVUivNlkilCtW
# 4nz1Vc16dROAS9c4Kvpv6e/U6aRz+bfCtjVEOE3/qQDaUvmUeLY58RH5fzSyYhsA
# DW63Z9teoOQrARzAwGbuhOxgF/xHIZcdaFvOyo6u0V7I7fQo8bj3jOrXYL5My4Da
# OVKepPH/Y5d+yGbSHWUT7RvhAUoErEsucK7O37Xsk1u0sEZ18tOsO7jP9lhjsvwo
# qY2JzvSZy8o/Ue/JtX4TY/reTmgUa4K6upkocvFrFKwoSaYw1cYINiqT7+f3SzaC
# bpVBaObNgMvdQ6g2qYmC8vLvkbTCQGoYybLZBy3rMIcmgmSnLt/kESb8aNR9LjXf
# r2loInE57RkafI7J66GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNjE1
# NTdaMC8GCSqGSIb3DQEJBDEiBCD0PJo5TkIcHRTlgluftKp+/n4GjP3IJBKWcqLY
# XCfVajANBgkqhkiG9w0BAQEFAASCAgCTKw1zXpwUi2r3QF8XpB2iEP1u+tWRyGaF
# IR3BxW0Z9L5RsT6JjHj5XOGdQ7ovucvYsghvzVNqnR0pIol7RR3/N7QfegLwes10
# fFABvVka6u3uOKEXwrWmExYQjZkY5Bn7LWzXmwl4K76qs/EXfbtSza5swQY/L48Z
# DE6UUhzu30bborrrdhkyIQ2ROd1Lu2EiwNRPd5gsZYA7TGFJcbx8CLrjRQaRNaJg
# 5zDNPncWbNfbmFCx7UKEX3S2lZ2d2/Y1F/AGhBaWeGy0Vg3zfcSx2t9OTNT3cld9
# UCufV38IDgiHGFWabkC19g55SrNWTrFD3fcYDKKfkz0regULf4/ioPBBciTxfK17
# v6WwXha0eCQX87tNSAWsNmFy6D5JR3XXUOeXlSCfZjw1nNlT0RaZJa3lNgr0GM18
# yDfrlt1r9MtP+wCi/FPKOLE3gigvABTbQqOfGeSbguro0F169PR/FRiD87ZJ9/Xm
# nSzXReXO3LZ3w4dW8QdE5fhFNMw46KiLjXQ0JYaM5+cEudmOpKisZoLKO/LFG+e7
# GnUnLqtc1vbB4jfj25rTRJL9JykoBi/QdgHOGx44L/bulRzZDqaCOvhzrOLXt7Q9
# KJJH/oA7/xtb29loK6SLvXgv6fgWiYVtG8vHdiuTF2Fa6WszL9prvDLOzdyJH9NG
# MnIm1vkLzw==
# SIG # End signature block
