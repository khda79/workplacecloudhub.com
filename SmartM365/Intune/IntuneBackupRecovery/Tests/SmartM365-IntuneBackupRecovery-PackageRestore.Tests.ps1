#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the restore of Win32 apps with their package: dry run, creation, upload in blocks,
    commit, assignments, relationships, interruptions and resume, rollback. The packages are fictitious;
    the simulated Intune keeps the blocks it receives and checks them with the key of the commit, as
    the real one. No network request.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Core', 'Catalog', 'Graph', 'Adapters', 'Protection', 'Packages', 'Backup', 'Mapping', 'Restore')) {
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
    $script:MainId = 'a0000002-c8d9-4e0f-b1a2-b3c4d5e6f702'
    $script:BaseId = 'a0000020-c8d9-4e0f-b1a2-b3c4d5e6f720'
    $script:CloudSas = 'https://contosostorage.blob.core.windows.net/content/{0}?sv=1&sig=FakeSasSignature-NotReal{1}'  # secret-scan:allow
    $script:Apps = '/beta/deviceAppManagement/mobileApps'
    $script:Store = Join-Path $TestDrive 'store'
    $script:Protection = New-TestProtection

    # Source tenant: the main app, with a category, an assignment, rules given twice as Intune does, and a
    # dependency on a second Win32 app. Backup of both with their packages.
    $packages = Join-Path $TestDrive 'packages'
    $script:Main = New-TestIntuneWin -Path (Join-Path $packages 'main.intunewin') -Size 90000
    $script:Base = New-TestIntuneWin -Path (Join-Path $packages 'base.intunewin') -Size 15000 -SetupFile 'base.msi'
    $script:Contents = @{ $script:MainId = $script:Main.Content; $script:BaseId = $script:Base.Content }
    $rule = [ordered]@{ '@odata.type' = '#microsoft.graph.win32LobAppFileSystemRule'; ruleType = 'detection'; path = 'C:\Program Files\Contoso'; fileOrFolderName = 'tool.exe'; check32BitOn64System = $false; operationType = 'exists'; operator = 'notConfigured'; comparisonValue = $null }
    $full = {
        param($Id, $Name)
        [ordered]@{
            '@odata.type' = '#microsoft.graph.win32LobApp'; id = $Id; displayName = $Name; description = 'Contoso'; publisher = 'Contoso'; largeIcon = $null; isFeatured = $false; notes = $null; roleScopeTagIds = @('0')
            createdDateTime = '2026-11-02T08:15:30Z'; lastModifiedDateTime = '2026-11-02T08:15:30Z'; uploadState = 1; publishingState = 'published'; isAssigned = $true; dependentAppCount = 0; supersedingAppCount = 0; supersededAppCount = 0
            committedContentVersion = '1'; size = 90000; fileName = 'tool.intunewin'; setupFilePath = 'setup.exe'; installCommandLine = 'setup.exe /q'; uninstallCommandLine = 'setup.exe /x'; applicableArchitectures = 'none'; allowedArchitectures = 'x64,arm64'
            minimumSupportedWindowsRelease = '1607'; displayVersion = '1.0'; allowAvailableUninstall = $false; minimumFreeDiskSpaceInMB = $null; activeInstallScript = $null; activeUninstallScript = $null; msiInformation = $null
            rules = @($rule); detectionRules = @([ordered]@{ '@odata.type' = '#microsoft.graph.win32LobAppFileSystemDetection'; path = 'C:\Program Files\Contoso'; fileOrFolderName = 'tool.exe'; detectionType = 'exists' }); requirementRules = @()
            installExperience = [ordered]@{ runAsAccount = 'system'; deviceRestartBehavior = 'suppress'; maxRunTimeInMinutes = 60 }; returnCodes = @([ordered]@{ returnCode = 0; type = 'success' })
        }
    }
    function New-TestSource([string]$Name, [scriptblock]$Change = { }, [switch]$NoPackage) {
        $routes = $null
        Initialize-IbrFakeGraph -Mutate {
            param($t)
            $main = & $full $script:MainId 'Contoso LOB tool'; $base = & $full $script:BaseId 'Contoso base tool'
            $main['categories'] = @([ordered]@{ id = 'ca000001-b7c8-4d9e-a0f1-a2b3c4d5e601'; displayName = 'Contoso productivity' }); $base['categories'] = @()
            & $Change $main $base
            $list = $t.routes['GET beta /deviceAppManagement/mobileApps']
            $list.value = @(@($list.value) | Where-Object { $_.id -ne $script:MainId }) + @($main, $base)
            # Intune shows a dependency on both apps (test tenant, 2026-12-26).
            foreach ($app in $main, $base) {
                $root = "/deviceAppManagement/mobileApps/$($app.id)"
                foreach ($key in @($t.routes.Keys | Where-Object { $_ -like "GET beta $root*" })) { $t.routes.Remove($key) }
                $t.routes["GET beta $root"] = $app
                $t.routes["GET beta $root`?`$expand=categories"] = $app
                $t.routes["GET beta $root/relationships"] = @{ value = @(if ($app.id -eq $script:MainId) { [ordered]@{ '@odata.type' = '#microsoft.graph.mobileAppDependency'; id = 'x'; targetId = $script:BaseId; targetDisplayName = 'Contoso base tool'; targetType = 'child'; dependencyType = 'autoInstall' } } else { [ordered]@{ '@odata.type' = '#microsoft.graph.mobileAppDependency'; id = 'x'; targetId = $script:MainId; targetDisplayName = 'Contoso LOB tool'; targetType = 'parent'; dependencyType = 'autoInstall' } }) }
                $t.routes["GET beta $root/assignments"] = @{ value = @([ordered]@{ '@odata.type' = '#microsoft.graph.mobileAppAssignment'; id = 'as1'; intent = 'required'; source = 'direct'; settings = $null; target = [ordered]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'a1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02' } }) }
                $file = [ordered]@{ id = 'cf1'; name = 'IntunePackage.intunewin'; isCommitted = $true; isDependency = $false; sizeEncrypted = $script:Contents[$app.id].Length; azureStorageUri = $null }
                $t.routes["GET beta $root/microsoft.graph.win32LobApp/contentVersions/1/files"] = @{ value = @($file) }
                $file = Copy-IbrFakeValue $file; $file['azureStorageUri'] = $script:CloudSas -f $app.id, 0
                $t.routes["GET beta $root/microsoft.graph.win32LobApp/contentVersions/1/files/cf1"] = $file
            }
        }
        Set-IbrContentTransport -Transport { param($Uri, $Count) , [byte[]]$script:Contents[([Uri]$Uri).Segments[-1]][0..($Count - 1)] } -Confirm:$false
        $arguments = @{ Catalog = $script:Catalog; Types = @(Select-IbrCatalogType -Catalog $script:Catalog -Key AppWithContent, AppCategory); BackupRoot = (Join-Path $TestDrive "backup-$Name"); TenantId = $script:Tenant; Protection = $script:Protection }
        if (-not $NoPackage) { $arguments.PackageStore = $script:Store; $arguments.PackageSource = $packages }
        return (Invoke-IbrBackup @arguments).Path
    }
    $script:BackupPath = New-TestSource 'main'

    function Get-TestSource([string]$Path = $script:BackupPath, [string]$Store = $script:Store, $Key = $script:Protection, [switch]$NoEnable) {
        $source = Open-IbrBackupSource -Path $Path -Catalog $script:Catalog -Protection $script:Protection
        if (-not $NoEnable) { [void](Enable-IbrPackageRestore -Source $source -StoreRoot $Store -Protection $Key) }
        return $source
    }

    function Reset-TestTarget {
        Initialize-IbrFakeWritableGraph -Empty -Groups @(@{ id = 'b2000002-0000-4000-8000-000000000002'; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'contoso-devices-pilot'; securityEnabled = $true; mailEnabled = $false; groupTypes = @('DynamicMembership') })
        Enable-TestContentUpload
    }

    function Get-TestPlan($Source, [hashtable]$Change = @{}) {
        $types = @($script:Catalog.types | Where-Object { $_.referenceKind -in @('App', 'ScopeTag', 'AppCategory') })
        $script:Map = New-IbrReferenceMap -Source $Source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types $types) -TargetTenantId '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
        $arguments = @{ Source = $Source; Catalog = $script:Catalog; Map = $script:Map; Mode = 'MissingOnly'; TargetEnvironment = 'Test'; AllowUnvalidatedTypes = $true }
        foreach ($name in $Change.Keys) { $arguments[$name] = $Change[$name] }
        return (New-IbrRestorePlan @arguments)
    }
    # Same steps as the command line: preview, write policy, run.
    function Invoke-TestRun($Source, $Plan, [string]$Resume = '', [scriptblock]$Progress) {
        if ($Resume) { $preview = Get-IbrResumePreview -Plan $Plan -Source $Source -Catalog $script:Catalog -Map $script:Map -RunFolder $Resume -TargetEnvironment Test; $script:Preview = $preview.Items; $writes = $preview.Writes }
        else { $script:Preview = @(Get-IbrPlanChangePreview -Plan $Plan -Source $Source -Map $script:Map); $writes = Get-IbrPlanWritePattern -Plan $Plan -Source $Source -Preview $script:Preview }
        if (@($script:Preview | Where-Object { $_.status -in @('Error', 'TargetMissing') }).Count -gt 0) { throw 'Preview failed.' }
        Set-IbrGraphWritePolicy -AllowedPattern $(if (@($writes.Allowed).Count) { $writes.Allowed } else { '^$' }) -CreatePattern $writes.Create -Confirm:$false
        try {
            $run = Invoke-IbrRestorePlan -Plan $Plan -Source $Source -Catalog $script:Catalog -Map $script:Map -RunRoot (Join-Path $TestDrive 'runs') -ResumeRunFolder $Resume -AssignmentVerifyDelaySeconds @(0) -PackageProgress $Progress -Confirm:$false
            $script:Refused = @((Get-IbrGraphWritePolicyState).Refused)
            return $run
        }
        finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
    }
    function Get-TestApp([string]$Name = 'Contoso LOB tool') { @(Get-IbrFakeStoredItem -CollectionPath '/deviceAppManagement/mobileApps' | Where-Object { $_['displayName'] -eq $Name }) }
    function Get-TestItem($Object, [string]$Name = 'Contoso LOB tool') { @($Object | Where-Object displayName -eq $Name)[0] }
    function Get-TestBlob([string]$Name = 'Contoso LOB tool') {
        $app = @(Get-TestApp $Name)[0]
        $file = @($script:Cloud.Files.Values | Where-Object { $_.app -eq $app['id'] -and $_.version -eq $app['committedContentVersion'] })[0]
        if ($null -ne $file) { [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([byte[]]$script:Cloud.Blobs[$file.id])) }
    }
    function Get-TestHash($Package) { [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([byte[]]$Package.Content)) }
    function Copy-TestStore([string]$Name) { $target = Join-Path $TestDrive $Name; Copy-Item -LiteralPath $script:Store -Destination $target -Recurse; return $target }
}

AfterAll { Clear-IbrFakeGraph; Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false; Set-IbrContentTransport -Transport $null -UploadTransport $null -Confirm:$false }

Describe 'Creation of Win32 apps with their package' {
    BeforeAll {
        Reset-TestTarget
        $script:Progress = [Collections.Generic.List[object]]::new()
        $script:Source = Get-TestSource
        $script:Plan = Get-TestPlan $script:Source
        $script:PlanCalls = @($script:Cloud.Calls)
        $script:Run = Invoke-TestRun $script:Source $script:Plan -Progress { param($Name, $Sent, $Total) $script:Progress.Add(@($Name, $Sent, $Total)) }
    }

    It 'plans both apps, says what is sent, and reads only' {
        $item = Get-TestItem $script:Plan.items
        $item.action | Should -Be 'Create' -Because ($item.reasons -join ' ')
        $item.package.packageId | Should -Be $script:Main.PackageId
        $item.package.sizeEncrypted | Should -Be $script:Main.Content.Length
        ($item.limitations -join ' ') | Should -Not -BeLike '*package*'
        ($item.notes -join ' ') | Should -Not -BeLike '*cannot be downloaded*'
        @($script:PlanCalls | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
        $preview = Get-TestItem $script:Preview
        $preview.message | Should -BeLike 'Package setup.exe sent to Intune:*bytes.'
        $preview.writes | Should -Contain "POST $($script:Apps)/<new id>/microsoft.graph.win32LobApp/contentVersions/<version>/files/<file>/commit"
        $preview.writes | Should -Contain "PATCH $($script:Apps)/<new id>"
    }

    It 'creates, sends and publishes the exact package of each app' {
        $script:Refused.Count | Should -Be 0
        $script:Run.Status | Should -Be 'Completed' -Because (@($script:Run.Items | ForEach-Object { $_.error; $_.limitations; $_.validation.undocumented }) -join ' ')
        Get-TestBlob | Should -Be (Get-TestHash $script:Main)
        Get-TestBlob 'Contoso base tool' | Should -Be (Get-TestHash $script:Base)
        (Get-TestItem $script:Run.Items).operations | Should -Be @('CREATE', 'CONTENT', 'ASSIGN', 'RELATIONSHIP')
        @($script:Run.Items | ForEach-Object { $_.validation.status } | Select-Object -Unique) | Should -Be 'Verified'
        @($script:Cloud.Puts | Where-Object { $_ -like '*comp=block&*' }).Count | Should -Be 6 -Because '5 blocks for the first package, 1 for the second'
    }

    It 'assigns only a published app and restores its category and its dependency' {
        $app = @(Get-TestApp)[0]
        $calls = @($script:Cloud.Calls)
        $calls.IndexOf("POST $($script:Apps)/$($app['id'])/assign") | Should -BeGreaterThan $calls.IndexOf("PATCH $($script:Apps)/$($app['id'])")
        @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id $app['id'] -Suffix 'assignments')[0]['target']['groupId'] | Should -Be 'b2000002-0000-4000-8000-000000000002'
        @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id $app['id'] -Suffix 'relationships')[0]['targetId'] | Should -Be @(Get-TestApp 'Contoso base tool')[0]['id']
        @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id $app['id'] -Suffix 'categories').Count | Should -Be 1
    }

    It 'sends each rule once and nothing that Intune manages' {
        $body = @($script:Cloud.Bodies | Where-Object { $_['displayName'] -eq 'Contoso LOB tool' })[0]
        $body.Contains('rules') | Should -BeTrue
        foreach ($name in 'detectionRules', 'requirementRules', 'committedContentVersion', 'size', 'publishingState', 'uploadState', 'categories', 'relationships', 'activeInstallScript', 'largeIcon', 'id') { $body.Contains($name) | Should -BeFalse -Because $name }
        $patch = @($script:Cloud.Bodies | Where-Object { $_.Contains('committedContentVersion') })[0]
        @($patch.Keys | Sort-Object) | Should -Be @('@odata.type', 'committedContentVersion')
    }

    It 'tells the progress of the upload' {
        $mine = @($script:Progress | Where-Object { $_[0] -eq 'Contoso LOB tool' })
        $mine.Count | Should -Be 5
        $mine[-1][1] | Should -Be $script:Main.Content.Length
        $mine[-1][2] | Should -Be $script:Main.Content.Length
    }

    It 'never writes a key or an address to the log, the journal, the plan or the report' {
        $text = ($script:LogLines -join "`n") + (Get-ChildItem -LiteralPath $script:Run.RunFolder -Recurse -File | ForEach-Object { [IO.File]::ReadAllText($_.FullName) })
        foreach ($secret in @($script:Main.Key, $script:Base.Key, 'FakeSasSignature', 'blob.core', 'encryptionKey', 'Correct-Horse')) { $text.Contains($secret) | Should -BeFalse -Because $secret }  # secret-scan:allow
        ($script:Plan | ConvertTo-Json -Depth 20) | Should -Not -BeLike "*$($script:Main.Key)*"
    }

    It 'does nothing the second time' {
        $source = Get-TestSource
        $plan = Get-TestPlan $source @{ Mode = 'MissingAndUpdate' }
        $before = $script:Cloud.Puts.Count
        (Get-TestItem $plan.items).action | Should -Be 'Assign' -Because 'an existing app is never changed, only its assignments'
        (Get-TestItem $plan.items).PSObject.Properties['package'] | Should -BeNullOrEmpty
        @(Get-IbrPlanChangePreview -Plan $plan -Source $source -Map $script:Map | Where-Object { $_.typeKey -eq 'AppWithContent' }).status | Should -Be @('NoChange', 'NoChange')
        $script:Cloud.Puts.Count | Should -Be $before
    }

    It 'rolls back: only the created apps are deleted' {
        $other = New-IbrFakeStoredItem -CollectionKey 'beta /deviceAppManagement/mobileApps' -Body ([ordered]@{ '@odata.type' = '#microsoft.graph.win32LobApp'; displayName = 'Another app' })
        $preview = @(Get-IbrRollbackPreview -RunFolder $script:Run.RunFolder -Catalog $script:Catalog)
        @($preview | Where-Object status -eq 'Error').Count | Should -Be 0
        Set-IbrGraphWritePolicy -AllowedPattern @(Get-IbrRollbackWritePattern -Preview $preview) -Confirm:$false
        try { $rollback = Invoke-IbrRestoreRollback -RunFolder $script:Run.RunFolder -Catalog $script:Catalog -Confirm:$false } finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
        @($rollback.Items | Where-Object status -eq 'Failed').Count | Should -Be 0 -Because (@($rollback.Items.message) -join ' ')
        # Intune refuses to delete two linked apps (test tenant, 2026-12-26): the dependency is removed first, as announced.
        $first = @($preview | Where-Object { $_.operation -eq 'CREATE' -and $_.displayName -eq 'Contoso LOB tool' })[0]
        @($first.writes) | Should -Be @("POST $($script:Apps)/$($first.targetId)/updateRelationships", "DELETE $($script:Apps)/$($first.targetId)")
        @($rollback.Items | Where-Object operation -eq 'RELATIONSHIP').status | Should -Be 'NotNeeded'
        @(Get-IbrFakeStoredItem -CollectionPath '/deviceAppManagement/mobileApps' | ForEach-Object { $_['id'] }) | Should -Be @($other['id'])
    }
}

Describe 'Resume after a category link was refused' {
    It 'sends the missing link, announced by the preview, and no other one' {
        Reset-TestTarget
        $source = Get-TestSource
        $script:Cloud.Fail = 'categories/\$ref$'
        $first = Invoke-TestRun $source (Get-TestPlan $source)
        $first.Status | Should -Be 'CompletedWithErrors'
        $script:Cloud.Fail = ''
        $id = @(Get-TestApp)[0]['id']
        @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id $id -Suffix 'categories').Count | Should -Be 0
        $source = Get-TestSource
        [void](Get-TestPlan $source)
        $second = Invoke-TestRun $source (Read-IbrJsonFile -Path (Join-Path $first.RunFolder 'plan.json')) -Resume $first.RunFolder
        @((Get-TestItem $script:Preview).writes) | Should -Contain ('POST {0}/{1}/categories/$ref' -f $script:Apps, $id)
        $script:Refused.Count | Should -Be 0
        $second.Status | Should -Be 'Completed' -Because (@($second.Items | ForEach-Object { $_.error; $_.limitations; $_.validation.undocumented }) -join ' ')
        @(Get-TestApp).Count | Should -Be 1
        @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id $id -Suffix 'categories').Count | Should -Be 1
        $sent = @($script:Cloud.Calls | Where-Object { $_ -like '*categories/$ref' }).Count
        [void](Get-IbrResumePreview -Plan (Read-IbrJsonFile -Path (Join-Path $second.RunFolder 'plan.json')) -Source $source -Catalog $script:Catalog -Map $script:Map -RunFolder $second.RunFolder -TargetEnvironment Test).Items
        @($script:Cloud.Calls | Where-Object { $_ -like '*categories/$ref' }).Count | Should -Be $sent
    }

    It 'gives the Windows sign-in to a proxy, and still follows no redirection' {
        $handler = InModuleScope SmartM365.IntuneBackupRecovery.Packages { New-IbrContentHttpHandler }
        try {
            $handler.DefaultProxyCredentials | Should -Be ([Net.CredentialCache]::DefaultCredentials)
            $handler.AllowAutoRedirect | Should -BeFalse
            $handler.UseCookies | Should -BeFalse
            $handler.UseDefaultCredentials | Should -BeFalse -Because 'the storage server never gets the Windows sign-in'
        }
        finally { $handler.Dispose() }
    }
}

Describe 'Rollback of an app whose relationships changed after the restore' {
    BeforeEach {
        Reset-TestTarget
        $source = Get-TestSource
        $script:Linked = Invoke-TestRun $source (Get-TestPlan $source)
        $script:LinkedId = @(Get-TestApp 'Contoso LOB tool')[0]['id']
        $script:LinkedKey = "beta /deviceAppManagement/mobileApps/$($script:LinkedId)"
        $script:LinkedNow = @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id $script:LinkedId -Suffix 'relationships')
    }

    It 'keeps the app, its assignments and all its links when an administrator added <Case>' -ForEach @(
        @{ Case = 'a dependency'; Kind = 'mobileAppDependency'; SameApp = $false }
        @{ Case = 'a supersedence of the same app'; Kind = 'mobileAppSupersedence'; SameApp = $true }
    ) {
        $other = New-IbrFakeStoredItem -CollectionKey 'beta /deviceAppManagement/mobileApps' -Body ([ordered]@{ '@odata.type' = '#microsoft.graph.win32LobApp'; displayName = 'Another app' })
        $target = if ($SameApp) { $script:LinkedNow[0]['targetId'] } else { $other['id'] }
        Set-IbrFakeChildList -ItemKey $script:LinkedKey -Suffix 'relationships' -Values @($script:LinkedNow + @([ordered]@{ '@odata.type' = "#microsoft.graph.$Kind"; id = 'z'; targetId = $target; targetDisplayName = 'Added by hand'; targetType = 'child' }))
        $preview = @(Get-IbrRollbackPreview -RunFolder $script:Linked.RunFolder -Catalog $script:Catalog | Where-Object { $_.operation -eq 'CREATE' -and $_.displayName -eq 'Contoso LOB tool' })[0]
        $preview.status | Should -Be 'Error'
        $preview.message | Should -BeLike '*relationship(s) not made by this restore*Added by hand*'
        $assigned = @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id $script:LinkedId -Suffix 'assignments').Count
        $script:IbrFakeStore.Writes.Clear()
        $rollback = Invoke-IbrRestoreRollback -RunFolder $script:Linked.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        (@($rollback.Items | Where-Object { $_.operation -eq 'CREATE' -and $_.displayName -eq 'Contoso LOB tool' })[0]).message | Should -BeLike '*not made by this restore*'
        @($script:IbrFakeStore.Writes | Where-Object { $_.Path -like "*$($script:LinkedId)*" }).Count | Should -Be 0
        @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id $script:LinkedId -Suffix 'relationships').Count | Should -Be 2
        @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id $script:LinkedId -Suffix 'assignments').Count | Should -Be $assigned
        @(Get-TestApp 'Contoso LOB tool').Count | Should -Be 1
    }

    It 'records in the journal only the relationships that come from the backup' {
        $entries = @(Get-Content -LiteralPath (Join-Path $script:Linked.RunFolder 'journal.jsonl') | ConvertFrom-Json | Where-Object { $_.operation -eq 'RELATIONSHIP' -and $_.status -eq 'Started' })
        @($entries | ForEach-Object { @($_.relationshipKeys) }) | Should -Be @('#microsoft.graph.mobileAppDependency|' + $script:LinkedNow[0]['targetId'])
    }
}

Describe 'Rollback of an app that another app uses' {
    It 'keeps the app and the link of the other app, and says why' {
        Reset-TestTarget
        $source = Get-TestSource
        $run = Invoke-TestRun $source (Get-TestPlan $source)
        $base = @(Get-TestApp 'Contoso base tool')[0]['id']
        $other = New-IbrFakeStoredItem -CollectionKey 'beta /deviceAppManagement/mobileApps' -Body ([ordered]@{ '@odata.type' = '#microsoft.graph.win32LobApp'; displayName = 'Another app' })
        Set-IbrFakeChildList -ItemKey "beta /deviceAppManagement/mobileApps/$($other['id'])" -Suffix 'relationships' -Values @([ordered]@{ '@odata.type' = '#microsoft.graph.mobileAppDependency'; id = 'z'; targetId = $base; targetDisplayName = 'Contoso base tool'; targetType = 'child'; dependencyType = 'detect' })
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        (@($rollback.Items | Where-Object { $_.operation -eq 'CREATE' -and $_.displayName -eq 'Contoso base tool' })[0]).message | Should -BeLike '*child of another app*'
        @(Get-TestApp 'Contoso LOB tool').Count | Should -Be 0
        @(Get-TestApp 'Contoso base tool').Count | Should -Be 1
        @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id $other['id'] -Suffix 'relationships').Count | Should -Be 1
    }
}

Describe 'Apps that are not created' {
    BeforeEach { Reset-TestTarget }
    AfterEach { @($script:Cloud.Calls | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0 }

    It 'keeps the behaviour of 1.0 without the packages' {
        $item = Get-TestItem (Get-TestPlan (Get-TestSource -NoEnable)).items
        $item.action | Should -Be 'Blocked'
        ($item.reasons -join ' ') | Should -BeLike '*objects cannot be created by the tool*'
    }

    It 'blocks an app whose package is not usable (<Case>)' -ForEach @(
        @{ Case = 'missing'; Text = '*not in the library*' }
        @{ Case = 'damaged'; Text = '*fails authentication*' }
        @{ Case = 'other package'; Text = '*SHA-256*' }
        @{ Case = 'wrong password'; Text = '*cannot be used*' }
    ) {
        $store = Copy-TestStore ('store-' + ($Case -replace ' ', ''))
        $folder = Join-Path $store $script:Tenant
        $file = Join-Path $folder ($script:Main.PackageId + '.ibrpkg')
        $key = $script:Protection
        switch ($Case) {
            'missing' { Remove-Item -LiteralPath $file }
            'damaged' { $bytes = [IO.File]::ReadAllBytes($file); $bytes[-3000] = $bytes[-3000] -bxor 1; [IO.File]::WriteAllBytes($file, $bytes) }
            'other package' { Copy-Item -LiteralPath (Join-Path $folder ($script:Base.PackageId + '.ibrpkg')) -Destination $file -Force }
            'wrong password' { $key = New-TestProtection 'Another-Password-2027' }  # secret-scan:allow
        }
        $item = Get-TestItem (Get-TestPlan (Get-TestSource -Store $store -Key $key)).items
        $item.action | Should -Be 'Blocked'
        ($item.reasons -join ' ') | Should -BeLike $Text
    }

    It 'blocks an app that the backup cannot recreate (<Case>)' -ForEach @(
        @{ Case = 'nopackage'; Text = '*made without the app packages*' }
        @{ Case = 'script'; Text = '*script kept in Intune*' }
        @{ Case = 'nocontent'; Text = '*was not saved with the backup (NoContent)*' }
    ) {
        $change = switch ($Case) { 'script' { { param($Main) $Main['activeInstallScript'] = [ordered]@{ targetId = 'script-1' } } } 'nocontent' { { param($Main) $Main['committedContentVersion'] = $null } } default { { } } }
        $path = New-TestSource $Case -Change $change -NoPackage:($Case -eq 'nopackage')
        Reset-TestTarget
        $item = Get-TestItem (Get-TestPlan (Get-TestSource -Path $path)).items
        $item.action | Should -Be 'Blocked'
        ($item.reasons -join ' ') | Should -BeLike $Text
    }

    It 'creates the app without the validation mode, on a Production target too, only with its package' {
        foreach ($environment in 'Test', 'Production') {
            (Get-TestItem (Get-TestPlan (Get-TestSource) @{ AllowUnvalidatedTypes = $false; TargetEnvironment = $environment }).items).action | Should -Be 'Create' -Because $environment
            (Get-TestItem (Get-TestPlan (Get-TestSource -NoEnable) @{ AllowUnvalidatedTypes = $false; TargetEnvironment = $environment }).items).action | Should -Not -Be 'Create' -Because $environment
        }
    }

    It 'asks for the validation mode when the creation has no validated level, which a Production target never gets' {
        InModuleScope SmartM365.IntuneBackupRecovery.Restore { $script:IbrPackageCreateLevel = 'None' }
        try {
            $item = Get-TestItem (Get-TestPlan (Get-TestSource) @{ AllowUnvalidatedTypes = $false }).items
            $item.action | Should -Be 'Blocked'
            ($item.reasons -join ' ') | Should -BeLike '*not been validated on a real tenant*'
            (Get-TestItem (Get-TestPlan (Get-TestSource) @{ AllowUnvalidatedTypes = $false; TargetEnvironment = 'Production' }).items).action | Should -Be 'Blocked'
        }
        finally { InModuleScope SmartM365.IntuneBackupRecovery.Restore { $script:IbrPackageCreateLevel = 'Partial' } }
        { Get-TestPlan (Get-TestSource) @{ TargetEnvironment = 'Production' } } | Should -Throw '*only for a target tenant profile with Environment=Test*'
    }

    It 'creates nothing when the package disappears or changes after the plan' {
        $store = Copy-TestStore 'store-later'
        $source = Get-TestSource -Store $store
        $plan = Get-TestPlan $source @{ IncludeKey = @("AppWithContent|$($script:MainId)"); IncludeType = @('AppWithContent') }
        # The category is not in this plan: it is not needed to prove that nothing is sent.
        $plan.items[0].action = 'Create'
        Remove-Item -LiteralPath (Join-Path $store "$($script:Tenant)\$($script:Main.PackageId).ibrpkg")
        $run = Invoke-IbrRestorePlan -Plan $plan -Source $source -Catalog $script:Catalog -Map $script:Map -RunRoot (Join-Path $TestDrive 'runs') -Confirm:$false
        $run.Items[0].status | Should -Be 'Failed'
        $run.Items[0].error | Should -BeLike '*not in the library*'
    }

    It 'refuses a plan that asks for the creation without the package, or with another one' {
        $source = Get-TestSource
        $plan = Get-TestPlan $source
        $invoke = { param($UsedSource) Invoke-IbrRestorePlan -Plan $plan -Source $UsedSource -Catalog $script:Catalog -Map $script:Map -RunRoot (Join-Path $TestDrive 'runs') -Confirm:$false }
        { & $invoke (Get-TestSource -NoEnable) } | Should -Throw '*cannot be created without its package*'
        (Get-TestItem $plan.items).package.sha256 = 'A' * 64
        { & $invoke $source } | Should -Throw '*not the one of the backup*'
    }
}

Describe 'Copy of an app' {
    It 'creates the copy with its package and leaves the existing app alone' {
        Reset-TestTarget
        $existing = New-IbrFakeStoredItem -CollectionKey 'beta /deviceAppManagement/mobileApps' -Body ([ordered]@{ '@odata.type' = '#microsoft.graph.win32LobApp'; displayName = 'Contoso LOB tool'; committedContentVersion = '7' })
        [void](New-IbrFakeStoredItem -CollectionKey 'beta /deviceAppManagement/mobileAppCategories' -Body ([ordered]@{ displayName = 'Contoso productivity' }))
        $source = Get-TestSource
        $run = Invoke-TestRun $source (Get-TestPlan $source @{ Mode = 'Copy'; IncludeType = @('AppWithContent') })
        (Get-TestItem $run.Items).status | Should -Be 'Succeeded' -Because (Get-TestItem $run.Items).error
        Get-TestBlob 'Contoso LOB tool (restored)' | Should -Be (Get-TestHash $script:Main)
        @($script:Cloud.Calls | Where-Object { $_ -notlike 'GET *' -and $_ -like "*$($existing['id'])*" }).Count | Should -Be 0
        @(Get-TestApp)[0]['committedContentVersion'] | Should -Be '7'
    }
}

Describe 'Upload problems' {
    BeforeEach { Reset-TestTarget; $script:Source = Get-TestSource; $script:Plan = Get-TestPlan $script:Source }

    It 'asks for a new address when the old one is refused (HTTP 403)' {
        foreach ($status in 201, 201, 403) { $script:Cloud.Answers.Enqueue($status) }
        $run = Invoke-TestRun $script:Source $script:Plan
        $run.Status | Should -Be 'Completed' -Because (@($run.Items.error) -join ' ')
        $script:Cloud.Renewed | Should -Be 1
        $script:Refused.Count | Should -Be 0
        Get-TestBlob | Should -Be (Get-TestHash $script:Main)
        Get-TestBlob 'Contoso base tool' | Should -Be (Get-TestHash $script:Base)
    }

    It 'sends a block again after a busy answer or a network cut, without showing the address' {
        foreach ($status in 503, -1, 429, 201, 500) { $script:Cloud.Answers.Enqueue($status) }
        (Invoke-TestRun $script:Source $script:Plan).Status | Should -Be 'Completed'
        Get-TestBlob | Should -Be (Get-TestHash $script:Main)
        ($script:LogLines -join "`n") | Should -BeLike '*attempt 1 of 6*'
        ($script:LogLines -join "`n") | Should -Not -BeLike '*FakeSas*'  # secret-scan:allow
    }

    It 'stops the app and its assignments when Azure refuses for good (<_.Status>)' -ForEach @(@{ Status = 400 }, @{ Status = 403 }, @{ Status = 503 }) {
        foreach ($number in 1..40) { $script:Cloud.Answers.Enqueue($Status) }
        $run = Invoke-TestRun $script:Source $script:Plan
        # The base app comes first, the other one depends on it.
        $item = Get-TestItem $run.Items 'Contoso base tool'
        (Get-TestItem $run.Items).status | Should -Be 'Skipped'
        $item.status | Should -Be 'Failed'
        $item.error | Should -BeLike "*HTTP $Status*"
        $item.error | Should -Not -BeLike '*https*'
        @($script:Cloud.Calls | Where-Object { $_ -like '*/assign' -or $_ -like 'PATCH *' }).Count | Should -Be 0
        @($script:Cloud.Calls | Where-Object { $_ -like '*/updateRelationships' }).Count | Should -Be 0
    }

    It 'does not publish a content that Intune refuses at the commit' {
        $script:Cloud.CommitFails = $true
        $run = Invoke-TestRun $script:Source $script:Plan
        (Get-TestItem $run.Items 'Contoso base tool').error | Should -BeLike '*commitFileFailed*'
        @($script:Cloud.Calls | Where-Object { $_ -like 'PATCH *' }).Count | Should -Be 0
    }

    It 'sends nothing to an address that is not an Azure storage' {
        $saved = $script:CloudSas
        $script:CloudSas = 'https://contoso.example.com/{0}?x={1}'
        try { $run = Invoke-TestRun $script:Source $script:Plan } finally { $script:CloudSas = $saved }
        (Get-TestItem $run.Items 'Contoso base tool').error | Should -BeLike '*not a known Azure storage address*'
        $script:Cloud.Puts.Count | Should -Be 0
    }
}

Describe 'Interruption and resume' {
    BeforeEach { Reset-TestTarget }

    It 'finishes the same app after a stop at <Stage>; uploads of its package in all: <Files>' -ForEach @(
        @{ Stage = 'the content version'; Fail = '^POST .*/contentVersions$'; Status = 0; Files = 1 }
        @{ Stage = 'the third block'; Fail = ''; Status = 400; Files = 1 }
        @{ Stage = 'the commit'; Fail = '/commit$'; Status = 0; Files = 1 }
        @{ Stage = 'the content file'; Fail = '/files$'; Status = 0; Files = 1 }
        @{ Stage = 'the publication'; Fail = '^PATCH '; Status = 0; Files = 1 }
        @{ Stage = 'the assignments'; Fail = '/assign$'; Status = 0; Files = 1 }
    ) {
        $source = Get-TestSource
        $plan = Get-TestPlan $source
        $script:Cloud.Fail = $Fail
        if ($Status) { foreach ($value in 201, 201, 201, 201, 400) { $script:Cloud.Answers.Enqueue($value) } }
        $first = Invoke-TestRun $source $plan
        $first.Status | Should -Be 'CompletedWithErrors'
        $script:Cloud.Fail = ''; $script:Cloud.Answers.Clear()
        $stopped = @($first.Items | Where-Object status -eq 'Failed')[0].displayName

        $source = Get-TestSource
        [void](Get-TestPlan $source)
        $saved = Read-IbrJsonFile -Path (Join-Path $first.RunFolder 'plan.json')
        $second = Invoke-TestRun $source $saved -Resume $first.RunFolder
        $second.Status | Should -Be 'Completed' -Because (@($second.Items | ForEach-Object { $_.error; $_.limitations; $_.validation.undocumented }) -join ' ')
        $script:Refused.Count | Should -Be 0
        foreach ($name in 'Contoso LOB tool', 'Contoso base tool') { @(Get-TestApp $name).Count | Should -Be 1 -Because 'an app is never created twice' }
        Get-TestBlob | Should -Be (Get-TestHash $script:Main)
        Get-TestBlob 'Contoso base tool' | Should -Be (Get-TestHash $script:Base)
        @($script:Cloud.Files.Values | Where-Object { $_.app -eq @(Get-TestApp $stopped)[0]['id'] }).Count | Should -Be $Files
        @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id @(Get-TestApp)[0]['id'] -Suffix 'assignments').Count | Should -Be 1
    }

    It 'does not send the package again when the app was published just before the stop' {
        $source = Get-TestSource
        $first = Invoke-TestRun $source (Get-TestPlan $source)
        # The journal of a run stopped after the publication: the content operation is started, never finished.
        $journal = Join-Path $first.RunFolder 'journal.jsonl'
        $lines = [IO.File]::ReadAllLines($journal); $stop = @(0..($lines.Count - 1) | Where-Object { $lines[$_] -like '*"CONTENT"*"Started"*' })[0]
        [IO.File]::WriteAllLines($journal, [string[]]$lines[0..$stop])
        $sent = $script:Cloud.Puts.Count
        $source = Get-TestSource; [void](Get-TestPlan $source)
        $preview = Get-IbrResumePreview -Plan (Read-IbrJsonFile -Path (Join-Path $first.RunFolder 'plan.json')) -Source $source -Catalog $script:Catalog -Map $script:Map -RunFolder $first.RunFolder -TargetEnvironment Test
        $started = ($lines[$stop] | ConvertFrom-Json)
        $shown = @($preview.Items | Where-Object key -eq $started.itemKey)[0]
        $shown.status | Should -Be 'WillWrite'
        @($shown.writes | Where-Object { $_ -like '*/contentVersions' }).Count | Should -Be 1
        $result = InModuleScope SmartM365.IntuneBackupRecovery.Packages -Parameters @{ Item = @($source.Items | Where-Object Key -eq $started.itemKey)[0]; Id = $started.targetId } {
            param($Item, $Id)
            $package = Open-IbrBackupPackage -Entry $Item.Package.Entry -StoreRoot $Item.Package.StoreRoot -TenantId $Item.Package.TenantId -Protection $Item.Package.Protection
            try { Publish-IbrAppContent -AppId $Id -ODataType '#microsoft.graph.win32LobApp' -Package $package -Resume -Confirm:$false } finally { Close-IbrIntuneWin -Package $package }
        }
        $result.Reused | Should -BeTrue
        $script:Cloud.Puts.Count | Should -Be $sent
    }

    It 'asks a new address when the one of the interrupted upload is <Case>' -ForEach @(
        @{ Case = 'refused'; State = 'azureStorageUriRequestSuccess'; Answer = 403 }
        @{ Case = 'no longer given'; State = 'azureStorageUriRequestTimedOut'; Answer = 0 }
        @{ Case = 'lost by a failed commit'; State = 'commitFileFailed'; Answer = 0 }
    ) {
        $source = Get-TestSource
        foreach ($value in 201, 201, 201, 201, 400) { $script:Cloud.Answers.Enqueue($value) }
        $first = Invoke-TestRun $source (Get-TestPlan $source)
        $first.Status | Should -Be 'CompletedWithErrors'
        $script:Cloud.Answers.Clear()
        @($script:Cloud.Files.Values | Where-Object { -not $_.isCommitted })[0].uploadState = $State
        if ($Answer) { $script:Cloud.Answers.Enqueue($Answer) }
        $renewed = $script:Cloud.Renewed
        $source = Get-TestSource; [void](Get-TestPlan $source)
        $second = Invoke-TestRun $source (Read-IbrJsonFile -Path (Join-Path $first.RunFolder 'plan.json')) -Resume $first.RunFolder
        $second.Status | Should -Be 'Completed' -Because (@($second.Items | ForEach-Object { $_.error }) -join ' ')
        $script:Cloud.Renewed | Should -Be ($renewed + 1)
        Get-TestBlob | Should -Be (Get-TestHash $script:Main)
    }

    It 'never replaces another content on a resume' {
        $source = Get-TestSource
        [void](Invoke-TestRun $source (Get-TestPlan $source))
        $before = $script:Cloud.Calls.Count
        $id = @(Get-TestApp 'Contoso base tool')[0]['id']
        {
            InModuleScope SmartM365.IntuneBackupRecovery.Packages -Parameters @{ Item = (Get-TestItem $source.Items); Id = $id } {
                param($Item, $Id)
                $package = Open-IbrBackupPackage -Entry $Item.Package.Entry -StoreRoot $Item.Package.StoreRoot -TenantId $Item.Package.TenantId -Protection $Item.Package.Protection
                try { Publish-IbrAppContent -AppId $Id -ODataType '#microsoft.graph.win32LobApp' -Package $package -Resume -Confirm:$false } finally { Close-IbrIntuneWin -Package $package }
            }
        } | Should -Throw '*already delivers another content*'
        @($script:Cloud.Calls | Select-Object -Skip $before | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
    }

    It 'refuses a resume without the packages, without the validation mode, or without the file' {
        $source = Get-TestSource
        $script:Cloud.Fail = '/commit$'
        $first = Invoke-TestRun $source (Get-TestPlan $source)
        $script:Cloud.Fail = ''
        $calls = $script:Cloud.Calls.Count
        $saved = Read-IbrJsonFile -Path (Join-Path $first.RunFolder 'plan.json')
        $preview = { param($Source) Get-IbrResumePreview -Plan $saved -Source $Source -Catalog $script:Catalog -Map $script:Map -RunFolder $first.RunFolder -TargetEnvironment Test }
        { & $preview (Get-TestSource -NoEnable) } | Should -Throw '*cannot be created without its package*'
        (Get-TestItem (& $preview (Get-TestSource -Store (Join-Path $TestDrive 'nowhere'))).Failed 'Contoso base tool').message | Should -BeLike '*not in the library*'
        $saved.allowUnvalidatedTypes = $false
        InModuleScope SmartM365.IntuneBackupRecovery.Restore { $script:IbrPackageCreateLevel = 'None' }
        try { { & $preview (Get-TestSource) } | Should -Throw '*not been validated on a real tenant*' }
        finally { InModuleScope SmartM365.IntuneBackupRecovery.Restore { $script:IbrPackageCreateLevel = 'Partial' } }
        @($script:Cloud.Calls | Select-Object -Skip $calls | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
    }
}

Describe 'Encrypted package read without a plaintext file' {
    It 'gives the same bytes from any position' {
        $file = Get-ChildItem -LiteralPath $script:Store -Recurse -File | Select-Object -First 1
        $bytes = [Security.Cryptography.RandomNumberGenerator]::GetBytes(2500000)
        $path = Join-Path $TestDrive 'stream.ibrpkg'
        Protect-IbrFile -InputStream ([IO.MemoryStream]::new($bytes)) -Protection $script:Protection -DestinationPath $path -Confirm:$false
        $open = Open-IbrProtectedFile -Path $path -Protection $script:Protection
        try {
            $open.Stream.Length | Should -Be 2500000
            foreach ($position in 2499990, 0, 1048570, 2097152) {
                [void]$open.Stream.Seek($position, 'Begin')
                $part = [byte[]]::new(20); $count = $open.Stream.Read($part, 0, 20)
                $count | Should -Be ([Math]::Min(20, 2500000 - $position))
                [Convert]::ToHexString($part, 0, $count) | Should -Be ([Convert]::ToHexString($bytes, $position, $count))
            }
            { [IO.File]::OpenWrite($path) } | Should -Throw -Because 'nobody changes the file while it is read'
        }
        finally { $open.Stream.Dispose() }
        { [IO.File]::OpenWrite($path).Dispose() } | Should -Not -Throw
        $file | Should -Not -BeNullOrEmpty
    }

    It 'leaves no .intunewin file behind' {
        @(Get-ChildItem -LiteralPath $TestDrive -Recurse -File -Filter '*.intunewin' | Where-Object { $_.DirectoryName -ne (Join-Path $TestDrive 'packages') }).Count | Should -Be 0
    }
}

Describe 'Command line options' {
    It 'refuses package options that do not apply (<Text>)' -ForEach @(
        @{ Arguments = @('-Action', 'Plan', '-PackageSource', 'X'); Text = '*-PackageSource applies to -Action Backup only*' }
        @{ Arguments = @('-Action', 'Plan', '-PackageStore', 'X'); Text = '*-PackageStore needs -IncludePackages*' }
        @{ Arguments = @('-Action', 'Rollback', '-IncludePackages'); Text = '*do not apply to -Action Rollback*' }
    ) {
        $config = Join-Path $TestDrive 'cli.json'
        ConvertTo-Json ([ordered]@{ Tenants = [ordered]@{ lab = [ordered]@{ TenantId = $script:Tenant; AuthMode = 'Delegated'; Environment = 'Test' } }; Paths = [ordered]@{ LogDirectory = (Join-Path $TestDrive 'Logs'); BackupRoot = (Join-Path $TestDrive 'B'); RunRoot = (Join-Path $TestDrive 'R'); PackageStore = $script:Store } }) -Depth 5 | Set-Content -LiteralPath $config -Encoding utf8NoBOM
        $output = & (Get-Process -Id $PID).Path -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.ps1') @Arguments -Tenant lab -ConfirmTenant $script:Tenant -AcceptTermsOfUse -ConfigPath $config 2>&1
        $LASTEXITCODE | Should -Be 1
        ($output -join "`n") | Should -BeLike $Text
    }

    It 'opens the backup and its library for a plan, without any connection' {
        $config = Join-Path $TestDrive 'cli-plan.json'
        ConvertTo-Json ([ordered]@{ Tenants = [ordered]@{ lab = [ordered]@{ TenantId = $script:Tenant; AuthMode = 'Delegated'; Environment = 'Test' } }; Paths = [ordered]@{ LogDirectory = (Join-Path $TestDrive 'Logs'); BackupRoot = (Join-Path $TestDrive 'B'); RunRoot = (Join-Path $TestDrive 'R'); PackageStore = $script:Store } }) -Depth 5 | Set-Content -LiteralPath $config -Encoding utf8NoBOM
        $command = "& '{0}' -Action Plan -Tenant lab -BackupPath '{1}' -IncludePackages -ValidateOnly -ConfigPath '{2}' -ArchivePassword (ConvertTo-SecureString 'Correct-Horse-Battery-42' -AsPlainText -Force); exit `$LASTEXITCODE" -f (Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.ps1'), $script:BackupPath, $config  # secret-scan:allow
        $output = & (Get-Process -Id $PID).Path -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command $command 2>&1
        $LASTEXITCODE | Should -Be 0 -Because ($output -join ' ')
        ($output -join "`n") | Should -BeLike '*apps with a saved package: 2*'
    }
}

Describe 'Live validation tools with packages' {
    BeforeAll {
        foreach ($name in 'LiveValidation', 'LiveCampaign') { Import-Module (Join-Path $script:AppRoot "Tools\LiveValidation\SmartM365.IntuneBackupRecovery.$name.psm1") -Force }
        $script:Opened = Expand-IbrEncryptedBackup -Path $script:BackupPath -Protection $script:Protection -Destination (Join-Path $TestDrive 'opened') -Confirm:$false
        $script:Target = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
        $script:New = "$($script:Apps)/<new id>"
        function Get-LiveWrite([string]$App) { $v = "$App/microsoft.graph.win32LobApp/contentVersions"; @("POST $v", "POST $v/<child id>/files", "POST $v/<child id>/files/<child id>/renewUpload", "POST $v/<child id>/files/<child id>/commit", "PATCH $App", "POST $App/assign") }
        function Invoke-LiveRestore([hashtable]$Change = @{}) {
            $script:LiveCount++
            $arguments = @{
                Run = (New-IbrLiveRun -OutputRoot (Join-Path $TestDrive 'live') -TenantId $script:Target -Scenario "p-$($script:LiveCount)" -Confirm:$false); Catalog = $script:Catalog; Source = (Open-IbrBackupSource -Path $script:Opened -Catalog $script:Catalog -Protection $null)
                TargetTenantId = $script:Target; RunRoot = (Join-Path $TestDrive 'live-runs'); IncludeKey = @("AppWithContent|$($script:BaseId)"); ExpectedAction = @('Create:AppWithContent'); ExpectedWrite = @("POST $($script:Apps)") + (Get-LiveWrite $script:New); Packages = $true
                AcceptPartial = $true  # The app that uses this one is not restored: its link is reported.
            }
            foreach ($key in $Change.Keys) { $arguments[$key] = $Change[$key] }
            return @(Invoke-IbrLiveRestoreScenario @arguments -Confirm:$false)[-1]
        }
        $script:LiveCount = 0
    }
    BeforeEach { Reset-TestTarget; Set-IbrLivePackageLibrary -StoreRoot $script:Store -Protection $script:Protection -Confirm:$false }
    AfterAll { Set-IbrLivePackageLibrary -Confirm:$false }

    It 'creates an app with its package within the announced writes, twice without a second creation' {
        $result = Invoke-LiveRestore @{ Execute = $true }
        $result.status | Should -Be 'Passed' -Because ($result.problems -join ' ')
        $result.idempotence.result | Should -Be 'NoChange'
        Get-TestBlob 'Contoso base tool' | Should -Be (Get-TestHash $script:Base)
    }

    It 'refuses packages without the library, before any request' {
        Set-IbrLivePackageLibrary -Confirm:$false
        { Invoke-LiveRestore } | Should -Throw '*needs the package library*'
        $script:Cloud.Calls.Count | Should -Be 0
    }

    It 'stops during the upload where it was planned, then the resume finishes the same app' {
        $all = @("POST $($script:Apps)") + (Get-LiveWrite $script:New)
        $rest = @(@($all | Where-Object { $_ -like '*/commit' }) + @($all | Where-Object { $_ -match '/(renewUpload|assign)$' -or $_ -like 'PATCH*' }))
        $first = @($all | Where-Object { $_ -notin $rest })
        $cut = Invoke-LiveRestore @{ Execute = $true; ExpectedWrite = $first; ExpectedNotSent = $rest }
        $cut.status | Should -Be 'Passed' -Because ($cut.problems -join ' ')
        $app = @(Get-TestApp 'Contoso base tool')[0]
        $app['publishingState'] | Should -Be 'notPublished'
        $resumed = Invoke-LiveRestore @{ Execute = $true; ExpectedAction = @('Assign:AppWithContent'); ExpectedWrite = @(Get-LiveWrite "$($script:Apps)/$($app['id'])" | Where-Object { $_ -notmatch '/(contentVersions|files)$' }); ResumeRunFolder = $cut.write.runFolder }
        $resumed.status | Should -Be 'Passed' -Because ($resumed.problems -join ' ')
        @(Get-TestApp 'Contoso base tool').Count | Should -Be 1
        Get-TestBlob 'Contoso base tool' | Should -Be (Get-TestHash $script:Base)
    }

    It 'fails when a run planned to stop during the upload does not start one' {
        $script:Cloud.Fail = 'contentVersions$'
        $all = @("POST $($script:Apps)") + (Get-LiveWrite $script:New)
        $rest = @(@($all | Where-Object { $_ -like '*/commit' }) + @($all | Where-Object { $_ -match '/(renewUpload|assign)$' -or $_ -like 'PATCH*' }))
        (Invoke-LiveRestore @{ Execute = $true; ExpectedWrite = @($all | Where-Object { $_ -notin $rest }); ExpectedNotSent = $rest }).status | Should -Be 'Failed'
    }

    It 'gives the id of the n-th object of a step, and refuses a number that does not exist' {
        InModuleScope SmartM365.IntuneBackupRecovery.LiveCampaign {
            $results = @{ c = [pscustomobject]@{ Targets = @([pscustomobject]@{ typeKey = 'AppWithContent'; targetId = 'one' }, [pscustomobject]@{ typeKey = 'AppWithContent'; targetId = 'two' }) } }
            (Resolve-IbrLiveCampaignParameter -Parameters @{ X = 'DELETE /a/{{targetId:c:AppWithContent:2}}' } -Results $results)['X'] | Should -Be 'DELETE /a/two'
            { Resolve-IbrLiveCampaignParameter -Parameters @{ X = '{{targetId:c:AppWithContent:3}}' } -Results $results } | Should -Throw '*no number 3*'
            { Resolve-IbrLiveCampaignParameter -Parameters @{ X = '{{targetId:c:AppWithContent}}' } -Results $results } | Should -Throw '*exactly one*'
        }
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDkNfccH0d3BlLw
# fJ3P897a/OIEroz2TQZLChDhSawQKaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEILMhJMFTBzkizzbQDw19h1blPPi3ha4UF6Vya2qt3CyfMA0GCSqG
# SIb3DQEBAQUABIIBgAUs3TpcPohtiRXcaGH65+r6TSMLoz8zCu4/4LIuEnWSsjXa
# +AGoL10dfoLvsBDH9IVTuwZLrzPrRhWO8hKJ65AEBjh8GfXK+SGwWvNDKVxrT+ib
# ycz5H2X8ubGx9CyZFB70HQE5Uzuygh2oLL30Jj2JOAWdvPY5qmdT1fp/vxL6hpYU
# hN7UwJBlCHp8V1mCIiylzqW8gObrauBLnpGVw2rtPMCUjTrTH62jEzn779xRjA7b
# vakcM/ztN82wSKfs/NqaA3Ga7FjS3w7HI4KaRPhyywEBEojI5qSHdEu2QNXYDelj
# uhE1sHu5N204TxVGBz4LByivq2V0D9VbfGlgCVLk3khlClAGBWAS0gcXEHPiHRTp
# AVDbLG7Rt4frSy0jFQkCylFpcHqovNDKBy6U3QbPBU0nKMxWRwykypXI0hG6f5Nd
# bbhml7aG2iEFXv7VYMppHk+tUEnvWFGsG2hl2j0opVRiyVYYbnzpw83Cy9Xyxb+l
# BsFrFf81/4GNnGP7NKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNjAw
# MzhaMC8GCSqGSIb3DQEJBDEiBCDBACA3s7EZitKGKDSi4rmePU8IxcmGkNDfy20r
# ZPHNDTANBgkqhkiG9w0BAQEFAASCAgCq9EnfPGCkfg4qFbIQJnTOOjyrmYi5eYwl
# l2E9AP38+2oQunYG77PPZjDWhd28fYjBBuO4xdlbC2ET01fGfD4eeSFIJeQKU6iM
# x/lEQvsQ3eyQ5d/O//vPj8NHspGci75ZjKUleH9BIi+TyqRrx7FoXLKPwu8Saekd
# KSEUr28Lr0YQGZlwRGew+37i5r0S0AzLPNynw1zgywqKmyz3BLzZZSiBMVotVT+e
# cQpk/qYdrptCwgsdtBA/HWRRdGliL6n4bQdjjSaerSty/rU0Fh5rwKaz0rBst8m5
# QM3l/aHVnf1Uh79/UUb0IRPOjhy8+6IUD3dMqTOn2ttlPOXK6j7Q+OaJESRpzCtL
# PMeIgpJtmqkFbC/HWdUviUO4RTk3ySPZ2utnVjd30rD0UOhWFAiKXIIfzgejROcm
# +DcEWoQ5+kpd8YJ2+wO+nI4X9X9qoRinoptvvUeEt9UGGGxAUCjx2h9ar++ABvAC
# CADnTqjqW0IfshS0AFEzxvo7NDao6WMQgxLyA5Ks1KKt2amLpEBTt8ac/ZrVIgX6
# 0jAETgCgklZ0LvqQQCV6Ez9+gNfJ+LT7eg3wLIR3WVtoV6Qhi/0ly0n1SA5Wf6Ls
# BrwLohwDEOa04PoGexZZjly2ZRVcqyHy7VFPCkV1gfHOKmw8mJqAGuIFIojI2nDK
# t7TqEpGw/g==
# SIG # End signature block
