#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the properties and names Intune refuses for notification message templates
    (type 15) and Windows Autopilot profiles (type 22), as seen on the test tenant on 2026-12-23
    (VALIDATION-MATRIX 6.63). The fake tenant answers HTTP 400 like Intune: defaultLocale in the
    creation of a template, locale in the update of a translation, isDefault false on the default translation, managementServiceAppId in the
    update of a profile, a hyphen in the name or the description of a profile, and
    preprovisioningAllowed turned on by an update, and the deletion of a profile that is still
    assigned (6.64). No network request is sent.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:TemplateId = 'c0000015-0000-4000-8000-00000000a015'
    $script:ProfileId = 'c0000022-0000-4000-8000-00000000a022'
    $script:Templates = '/deviceManagement/notificationMessageTemplates'
    $script:Profiles = '/deviceManagement/windowsAutopilotDeploymentProfiles'

    function Get-TestType([string]$Key) { @($script:Catalog.types | Where-Object key -eq $Key)[0] }
    function New-Message([string]$Locale, [string]$Subject, [bool]$Default) {
        [ordered]@{ id = "$($script:TemplateId)_$Locale"; lastModifiedDateTime = '2026-12-23T19:25:12Z'; locale = $Locale; subject = $Subject; messageTemplate = 'Fictitious message.'; isDefault = $Default }
    }
    function Initialize-RefusingTenant([switch]$NoObject, [hashtable]$Autopilot = @{}) {
        Initialize-IbrFakeWritableGraph -Empty -Groups @() -Mutate {
            param($store)
            foreach ($path in @($script:Templates, $script:Profiles)) { $store.Collections["beta $path"] = [ordered]@{} }
            if ($NoObject) { return }
            $store.Collections["beta $($script:Templates)"][$script:TemplateId] = [ordered]@{
                id = $script:TemplateId; displayName = 'Contoso notice'; description = $null; defaultLocale = 'en-us'; brandingOptions = 'includeCompanyLogo'; roleScopeTagIds = @('0'); lastModifiedDateTime = '2026-12-23T19:24:24Z'
            }
            $messages = [Collections.Generic.List[object]]::new(); $messages.Add((New-Message 'en-us' 'Notice' $true)); $messages.Add((New-Message 'fr-fr' 'Avis' $false))
            $store.Children["beta $($script:Templates)/$($script:TemplateId)"] = @{ localizedNotificationMessages = $messages }
            $item = [ordered]@{
                '@odata.type' = '#microsoft.graph.azureADWindowsAutopilotDeploymentProfile'; id = $script:ProfileId; displayName = 'Contoso Autopilot'; description = 'Fictitious profile.'
                language = 'os-default'; locale = 'os-default'; deviceNameTemplate = ''; deviceType = 'windowsPc'; hardwareHashExtractionEnabled = $false; preprovisioningAllowed = $false
                managementServiceAppId = $null; roleScopeTagIds = @('0'); createdDateTime = '2026-12-23T18:52:16Z'; lastModifiedDateTime = '2026-12-23T18:52:16Z'
            }
            foreach ($name in $Autopilot.Keys) { $item[$name] = $Autopilot[$name] }
            $store.Collections["beta $($script:Profiles)"][$script:ProfileId] = $item
        }
        $inner = Get-IbrGraphTransport
        $script:Refused = [Collections.Generic.List[string]]::new()
        # Optional script of a test: a returned value is the answer, a thrown error is the refusal.
        $script:Extra = @{ Script = $null }
        $extra = $script:Extra
        $refused = $script:Refused
        $store = $script:IbrFakeStore
        $profiles = "beta $($script:Profiles)"
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            $path = ([Uri]$Uri).AbsolutePath
            if ($null -ne $extra.Script) { $answer = & $extra.Script $Method $path; if ($null -ne $answer) { return $answer } }
            $data = if ($Method -in 'POST', 'PATCH' -and $Body) { ConvertFrom-Json -InputObject $Body -AsHashtable } else { @{} }
            $why = if ($Method -eq 'POST' -and $path -like '*/notificationMessageTemplates' -and $data.Contains('defaultLocale')) { 'defaultLocale' }
            elseif ($Method -eq 'PATCH' -and $path -like '*/notificationMessageTemplates/*' -and $path -notlike '*/localizedNotificationMessages/*' -and $data.Contains('defaultLocale')) { 'defaultLocale' }
            elseif ($Method -eq 'PATCH' -and $path -like '*/localizedNotificationMessages/*' -and $data.Contains('locale')) { 'Cannot Patch Locale Property.' }
            elseif ($Method -eq 'PATCH' -and $path -like '*/localizedNotificationMessages/*' -and $data.Contains('isDefault') -and -not $data['isDefault'] -and @($store.Children[($path -replace '^/beta', 'beta ' -replace '/localizedNotificationMessages/.*$')]['localizedNotificationMessages'] | Where-Object { $_['id'] -eq $path.Split('/')[-1] -and $_['isDefault'] }).Count) { 'Cannot set isDefault to false directly.' }
            elseif ($Method -eq 'DELETE' -and $path -match '/windowsAutopilotDeploymentProfiles/([^/]+)$' -and $store.Children["$profiles/$($Matches[1])"] -and @($store.Children["$profiles/$($Matches[1])"]['assignments'] | Where-Object { $_ }).Count) { 'still assigned' }
            elseif ($path -match '/windowsAutopilotDeploymentProfiles(/[^/]+)?$' -and $Method -in 'POST', 'PATCH') {
                if (@('displayName', 'description' | Where-Object { [string]$data[$_] -like '*-*' }).Count) { 'hyphen' }
                elseif ($Method -eq 'PATCH' -and $data.Contains('managementServiceAppId')) { 'managementServiceAppId' }
                elseif ($Method -eq 'PATCH' -and $data['preprovisioningAllowed'] -and -not $store.Collections[$profiles][$path.Split('/')[-1]]['preprovisioningAllowed']) { 'preprovisioningAllowed' }
            }
            if ($why) {
                $refused.Add($why)
                $exception = [Exception]::new("HTTP 400 BadRequest: $why")
                $exception | Add-Member -NotePropertyName Response -NotePropertyValue ([pscustomobject]@{ StatusCode = 400; Headers = [pscustomobject]@{ RetryAfter = $null } })
                throw $exception
            }
            $answer = & $inner $Method $Uri $Body
            # Like Intune: one default translation, the last one set.
            if ($Method -in 'POST', 'PATCH' -and $path -like '*/localizedNotificationMessages*' -and $data['isDefault']) {
                $list = $store.Children[($path -replace '^/beta', 'beta ' -replace '/localizedNotificationMessages.*$')]['localizedNotificationMessages']
                $new = if ($Method -eq 'PATCH') { $path.Split('/')[-1] } else { [string]$list[-1]['id'] }
                foreach ($entry in $list) { if ([string]$entry['id'] -ne $new) { $entry['isDefault'] = $false } }
            }
            return $answer
        }.GetNewClosure()
    }
    function New-RealBackup([string]$Key, [string]$Name) {
        (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Get-TestType $Key) -BackupRoot (Join-Path $TestDrive $Name) -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 23, 9, 0, 0, [DateTimeKind]::Utc))).Path
    }
    function New-TestPlan([string]$Key, [string]$Path, [scriptblock]$Change, [string]$Mode = 'MissingAndUpdate', [string]$CopySuffix = ' (restored)', [switch]$Gate) {
        $source = Import-IbrRestoreSource -Path $Path -Catalog $script:Catalog
        if ($Change) { & $Change @($source.Items | Where-Object TypeKey -eq $Key)[0] }
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @(Get-TestType $Key)
        $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:TargetTenant
        $plan = New-IbrRestorePlan -Source $source -Catalog $script:Catalog -Map $map -Mode $Mode -CopySuffix $CopySuffix -TargetEnvironment Test -AllowUnvalidatedTypes:(-not $Gate)
        [pscustomobject]@{ Source = $source; Map = $map; Plan = $plan; Item = @($plan.items | Where-Object typeKey -eq $Key)[0] }
    }
    function Invoke-TestRun([string]$Key, [string]$Path, [scriptblock]$Change, [string]$Mode = 'MissingAndUpdate') {
        $p = New-TestPlan $Key $Path $Change $Mode
        $preview = @(Get-IbrPlanChangePreview -Plan $p.Plan -Source $p.Source -Map $p.Map)
        $before = $script:IbrFakeStore.Writes.Count
        $run = Invoke-IbrRestorePlan -Plan $p.Plan -Source $p.Source -Catalog $script:Catalog -Map $p.Map -RunRoot (Join-Path $TestDrive 'runs') -Confirm:$false
        [pscustomobject]@{ Preview = $preview; Run = $run; Item = @($run.Report.items)[0]; Writes = @($script:IbrFakeStore.Writes | Select-Object -Skip $before) }
    }
    function Undo-TestRun($Result) { Invoke-IbrRestoreRollback -RunFolder $Result.Run.RunFolder -Catalog $script:Catalog -VerifyAttempts 1 -VerifyDelaySeconds 0 -Confirm:$false }
    function Get-Message([string]$Id) { Get-IbrFakeChild -CollectionPath $script:Templates -Id $Id -Suffix 'localizedNotificationMessages' }

    Initialize-RefusingTenant
    $script:TemplateBackup = New-RealBackup 'NotificationMessageTemplate' 'template'
    $script:ProfileBackup = New-RealBackup 'AutopilotProfile' 'profile'
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Notification template: a real backup is restored without the properties Intune refuses' {
    It 'the real backup holds defaultLocale and both translations' {
        $object = @((Import-IbrRestoreSource -Path $script:TemplateBackup -Catalog $script:Catalog).Items)[0].Envelope.object
        $object.defaultLocale | Should -Be 'en-us'
        @($object.localizedNotificationMessages.locale) | Should -Be @('en-us', 'fr-fr')
    }

    It 'creates the template again with both languages, texts and the default language, without defaultLocale' {
        Initialize-RefusingTenant -NoObject
        $result = Invoke-TestRun 'NotificationMessageTemplate' $script:TemplateBackup
        @($script:Refused) | Should -Be @()
        $result.Item.status | Should -Be 'Succeeded'
        $result.Item.validation.status | Should -Be 'Verified'
        $result.Writes[0].Body.Contains('defaultLocale') | Should -BeFalse
        $children = @($result.Writes | Where-Object Path -like '*/localizedNotificationMessages')
        @($children | ForEach-Object { '{0}|{1}|{2}' -f $_.Body['locale'], $_.Body['subject'], $_.Body['isDefault'] }) | Should -Be @('en-us|Notice|True', 'fr-fr|Avis|False')
    }

    It 'updates one translation without locale, leaves the other alone, and the rollback puts the text back' {
        Initialize-RefusingTenant
        $result = Invoke-TestRun 'NotificationMessageTemplate' $script:TemplateBackup { param($i) $i.Envelope.object.localizedNotificationMessages[1].subject = 'Avis modifie' }
        @($script:Refused) | Should -Be @()
        $result.Item.validation.status | Should -Be 'Verified'
        $patch = @($result.Writes | Where-Object { $_.Method -eq 'PATCH' -and $_.Path -like '*/localizedNotificationMessages/*' })
        $patch.Count | Should -Be 1
        $patch[0].Path | Should -BeLike '*_fr-fr'
        $patch[0].Body.Contains('locale') | Should -BeFalse
        @(Get-Message $script:TemplateId | ForEach-Object { '{0}|{1}' -f $_['locale'], $_['subject'] }) | Should -Be @('en-us|Notice', 'fr-fr|Avis modifie')
        $undo = Undo-TestRun $result
        @($script:Refused) | Should -Be @()
        @($undo.Items.verification) | Should -Be @('Verified')
        @(Get-Message $script:TemplateId | ForEach-Object { '{0}|{1}' -f $_['locale'], $_['subject'] }) | Should -Be @('en-us|Notice', 'fr-fr|Avis')
    }

    It 'changes the default language with one write, as previewed, and the rollback puts it back' {
        Initialize-RefusingTenant
        $default = { @(Get-Message $script:TemplateId | Where-Object { $_['isDefault'] } | ForEach-Object { $_['locale'] }) }
        $result = Invoke-TestRun 'NotificationMessageTemplate' $script:TemplateBackup { param($i) $m = $i.Envelope.object.localizedNotificationMessages; $m[0].isDefault = $false; $m[1].isDefault = $true }
        @($script:Refused) | Should -Be @()
        $result.Item.validation.status | Should -Be 'Verified'
        & $default | Should -Be @('fr-fr')
        $patch = @($result.Writes | Where-Object Path -like '*/localizedNotificationMessages/*')
        @($patch.Path) | Should -BeLike '*_fr-fr'
        @($result.Preview.writes | Where-Object { $_ -like '*/localizedNotificationMessages/*' }) | Should -BeLike 'PATCH *_fr-fr'
        $undo = Undo-TestRun $result
        @($script:Refused) | Should -Be @()
        @($undo.Items.verification) | Should -Be @('Verified')
        & $default | Should -Be @('en-us')
    }

    It 'writes the new default first when both texts change too, and never sends the flag as false' {
        Initialize-RefusingTenant
        $result = Invoke-TestRun 'NotificationMessageTemplate' $script:TemplateBackup { param($i) $m = $i.Envelope.object.localizedNotificationMessages; $m[0].isDefault = $false; $m[1].isDefault = $true; $m[0].subject = 'Changed'; $m[1].subject = 'Modifie' }
        @($script:Refused) | Should -Be @()
        $result.Item.validation.status | Should -Be 'Verified'
        $patch = @($result.Writes | Where-Object Path -like '*/localizedNotificationMessages/*')
        @($patch | ForEach-Object { '{0}|{1}' -f $_.Path.Split('_')[-1], $_.Body.Contains('isDefault') }) | Should -Be @('fr-fr|True', 'en-us|False')
        @($result.Preview.writes | Where-Object { $_ -like '*/localizedNotificationMessages/*' } | ForEach-Object { $_.Split('_')[-1] }) | Should -Be @('fr-fr', 'en-us')
    }

    It 'adds a missing language that becomes the default, and creates a template with its default first' {
        $change = { param($i) $m = $i.Envelope.object.localizedNotificationMessages; $m[0].isDefault = $false; $i.Envelope.object.localizedNotificationMessages += [pscustomobject]@{ id = 'x_de-de'; locale = 'de-de'; subject = 'Hinweis'; messageTemplate = 'Fiktiv.'; isDefault = $true } }
        Initialize-RefusingTenant
        $result = Invoke-TestRun 'NotificationMessageTemplate' $script:TemplateBackup $change
        @($script:Refused) | Should -Be @()
        $result.Item.validation.status | Should -Be 'Verified'
        @($result.Writes | Where-Object Path -like '*/localizedNotificationMessages*').Count | Should -Be 1
        Initialize-RefusingTenant -NoObject
        $result = Invoke-TestRun 'NotificationMessageTemplate' $script:TemplateBackup $change
        $result.Item.validation.status | Should -Be 'Verified'
        @($result.Writes | Where-Object Path -like '*/localizedNotificationMessages' | ForEach-Object { '{0}|{1}' -f $_.Body['locale'], $_.Body['isDefault'] }) | Should -Be @('de-de|True', 'en-us|False', 'fr-fr|False')
    }

    It 'reports, and does not hide, a backup without any default language' {
        Initialize-RefusingTenant
        $result = Invoke-TestRun 'NotificationMessageTemplate' $script:TemplateBackup { param($i) $i.Envelope.object.localizedNotificationMessages[0].isDefault = $false }
        @($script:Refused) | Should -Be @()
        $result.Item.validation.status | Should -Not -Be 'Verified'
    }

    It 'adds a language missing in the target with its locale' {
        Initialize-RefusingTenant
        $result = Invoke-TestRun 'NotificationMessageTemplate' $script:TemplateBackup { param($i) $i.Envelope.object.localizedNotificationMessages += [pscustomobject]@{ id = 'x_de-de'; locale = 'de-de'; subject = 'Hinweis'; messageTemplate = 'Fiktiv.'; isDefault = $false } }
        @($script:Refused) | Should -Be @()
        $post = @($result.Writes | Where-Object Method -eq 'POST')
        $post.Count | Should -Be 1
        $post[0].Body['locale'] | Should -Be 'de-de'
        $result.Item.validation.status | Should -Be 'Verified'
    }

    It 'never reports a rollback as verified while a language added by the update is still there' {
        Initialize-RefusingTenant
        $result = Invoke-TestRun 'NotificationMessageTemplate' $script:TemplateBackup { param($i) $i.Envelope.object.localizedNotificationMessages += [pscustomobject]@{ id = 'x_de-de'; locale = 'de-de'; subject = 'Hinweis'; messageTemplate = 'Fiktiv.'; isDefault = $false } }
        $undo = Undo-TestRun $result
        if (@(Get-Message $script:TemplateId).Count -gt 2) { @($undo.Items.verification) | Should -Be @('Failed') } else { @($undo.Items.verification) | Should -Be @('Verified') }
    }

    It 'still reports a default language that differs' {
        $type = Get-TestType 'NotificationMessageTemplate'
        $expected = [pscustomobject]@{ displayName = 'x'; localizedNotificationMessages = @([pscustomobject]@{ locale = 'en-us'; isDefault = $true }, [pscustomobject]@{ locale = 'fr-fr'; isDefault = $false }) }
        $actual = [pscustomobject]@{ displayName = 'x'; localizedNotificationMessages = @([pscustomobject]@{ locale = 'en-us'; isDefault = $false }, [pscustomobject]@{ locale = 'fr-fr'; isDefault = $true }) }
        @(Get-IbrRestoreDifference -Type $type -ExpectedObject $expected -ActualObject $actual).Count | Should -BeGreaterThan 0
    }
}

Describe 'Autopilot profile: managementServiceAppId never sent in an update' {
    It 'updates from a real backup and rolls the update back' {
        Initialize-RefusingTenant
        $result = Invoke-TestRun 'AutopilotProfile' $script:ProfileBackup { param($i) $i.Envelope.object.description = 'Fictitious profile changed.' }
        @($script:Refused) | Should -Be @()
        $result.Item.validation.status | Should -Be 'Verified'
        $result.Writes[0].Body.Contains('managementServiceAppId') | Should -BeFalse
        $undo = Undo-TestRun $result
        @($script:Refused) | Should -Be @()
        @($undo.Items.verification) | Should -Be @('Verified')
        $script:IbrFakeStore.Collections["beta $($script:Profiles)"][$script:ProfileId]['description'] | Should -Be 'Fictitious profile.'
    }

    It 'writes the assignments one by one after the update, and the rollback removes them' {
        Initialize-RefusingTenant
        $result = Invoke-TestRun 'AutopilotProfile' $script:ProfileBackup { param($i) $i.Envelope.object.description = 'Fictitious profile changed.'; $i.Assignments = @([pscustomobject]@{ id = 'a1'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' } }) }
        @($script:Refused) | Should -Be @()
        @($result.Writes | ForEach-Object Method) | Should -Be @('PATCH', 'POST')
        $result.Writes[1].Path | Should -BeLike '*/assignments'
        $undo = Undo-TestRun $result
        @($undo.Items.verification) | Should -Be @('Verified', 'Verified')
        @($script:IbrFakeStore.Writes)[-2].Method | Should -Be 'DELETE'
        @(Get-IbrFakeChild -CollectionPath $script:Profiles -Id $script:ProfileId -Suffix 'assignments').Count | Should -Be 0
    }

    It 'reports a different managementServiceAppId instead of sending it' {
        Initialize-RefusingTenant
        $result = Invoke-TestRun 'AutopilotProfile' $script:ProfileBackup { param($i) $i.Envelope.object.managementServiceAppId = '11111111-2222-4333-8444-555555555555' }
        $result.Writes.Count | Should -Be 0
        @($result.Preview[0].limitations | Where-Object { $_ -like 'managementServiceAppId differs*' }).Count | Should -Be 1
    }

    It 'sends preprovisioningAllowed as the backup holds it: the refusal of Intune is reported, never avoided' {
        Initialize-RefusingTenant
        $result = Invoke-TestRun 'AutopilotProfile' $script:ProfileBackup { param($i) $i.Envelope.object.preprovisioningAllowed = $true }
        @($script:Refused) | Should -Be @('preprovisioningAllowed')
        $result.Item.status | Should -Be 'Failed'
    }
}

Describe 'Autopilot profile: a hyphen in the name or the description is blocked by the plan' {
    It 'blocks <Case>, names the property and sends nothing' -ForEach @(
        @{ Case = 'a creation, name'; NoObject = $true; Property = 'displayName'; Value = 'Contoso - Autopilot' }
        @{ Case = 'a creation, description'; NoObject = $true; Property = 'description'; Value = 'User-driven profile' }
        @{ Case = 'an update, description'; NoObject = $false; Property = 'description'; Value = 'User-driven profile' }
    ) {
        Initialize-RefusingTenant -NoObject:$NoObject
        $result = Invoke-TestRun 'AutopilotProfile' $script:ProfileBackup { param($i) $i.Envelope.object.$Property = $Value }.GetNewClosure()
        @($script:Refused) | Should -Be @()
        $result.Writes.Count | Should -Be 0
        $result.Item.action | Should -Be 'Blocked'
        (@($result.Item.reasons) -join ' ') | Should -BeLike "*$Property*'-'*Intune refuses*"
    }

    It 'shows the reason outside validation mode too' {
        Initialize-RefusingTenant -NoObject
        $p = New-TestPlan 'AutopilotProfile' $script:ProfileBackup { param($i) $i.Envelope.object.description = 'User-driven' } -Gate
        (@($p.Item.reasons) -join ' ') | Should -BeLike '*Intune refuses*'
    }

    It 'checks the final name of a copy, suffix included' {
        Initialize-RefusingTenant
        (New-TestPlan 'AutopilotProfile' $script:ProfileBackup $null 'Copy' ' - copy').Item.action | Should -Be 'Blocked'
        (New-TestPlan 'AutopilotProfile' $script:ProfileBackup $null 'Copy' ' copy').Item.action | Should -Be 'Create'
    }

    It 'does not block assignments only: neither the name nor the description is written' {
        Initialize-RefusingTenant
        $p = New-TestPlan 'AutopilotProfile' $script:ProfileBackup { param($i) $i.Envelope.object.description = 'User-driven' } 'AssignmentsOnly'
        (@($p.Item.reasons) -join ' ') | Should -Not -BeLike '*Intune refuses*'
    }

    It 'accepts the other values that hold a hyphen, and names without one' {
        Initialize-RefusingTenant -NoObject
        $result = Invoke-TestRun 'AutopilotProfile' $script:ProfileBackup
        $result.Item.status | Should -Be 'Succeeded'
        $result.Writes[0].Body['locale'] | Should -Be 'os-default'
    }

    It 'applies to Autopilot profiles only' {
        @($script:Catalog.types | Where-Object { $_.restore -and $_.restore.PSObject.Properties['refusedCharacters'] } | ForEach-Object key) | Should -Be @('AutopilotProfile')
    }

    It 'refuses a catalog rule without a property name, characters or a reason' {
        $copy = Get-TestType 'AutopilotProfile' | ConvertTo-Json -Depth 20 | ConvertFrom-Json
        $copy.restore | Add-Member -NotePropertyName refusedCharacters -NotePropertyValue @([pscustomobject]@{ path = 'a.b' }) -Force
        @(Test-IbrRestoreSpec -Type $copy | Where-Object { $_ -like '*refusedCharacters*' }).Count | Should -Be 3
    }
}

Describe 'Autopilot profile: the rollback of a creation removes the assignments of the restore, then the profile' {
    BeforeAll {
        $script:AllDevices = '#microsoft.graph.allDevicesAssignmentTarget'
        $script:AllUsers = '#microsoft.graph.allLicensedUsersAssignmentTarget'
        $script:WithAssignments = {
            param($i)
            $i.Assignments = @(@('a1', $script:AllDevices), @('a2', $script:AllUsers) | ForEach-Object { [pscustomobject]@{ id = $_[0]; target = [pscustomobject]@{ '@odata.type' = $_[1] } } })
        }
        function New-Refusal([int]$Status) {
            $exception = [Exception]::new("HTTP $Status")
            $exception | Add-Member -NotePropertyName Response -NotePropertyValue ([pscustomobject]@{ StatusCode = $Status; Headers = [pscustomobject]@{ RetryAfter = $null } })
            return $exception
        }
        function New-AssignedProfile {
            Initialize-RefusingTenant -NoObject
            $result = Invoke-TestRun 'AutopilotProfile' $script:ProfileBackup $script:WithAssignments
            if ($result.Item.status -ne 'Succeeded') { throw "The restore of the test failed: $($result.Item.error)" }
            $script:NewId = [string]$result.Item.targetId
            $script:AfterRestore = $script:IbrFakeStore.Writes.Count
            return $result
        }
        function Get-RollbackWrite { @($script:IbrFakeStore.Writes | Select-Object -Skip $script:AfterRestore) }
        function Get-ProfileAssignment { @(Get-IbrFakeChild -CollectionPath $script:Profiles -Id $script:NewId -Suffix 'assignments') }
        function Test-ProfileKept { $script:IbrFakeStore.Collections["beta $($script:Profiles)"].Contains($script:NewId) }
        function Add-ForeignAssignment { $script:IbrFakeStore.Children["beta $($script:Profiles)/$($script:NewId)"]['assignments'].Add([ordered]@{ id = 'foreign'; target = [ordered]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = '11111111-2222-4333-8444-555555555555' } }) }
        function Get-CreateItem($Items) { @($Items | Where-Object operation -eq 'CREATE')[0] }
    }

    It 'deletes both assignments, then the profile, and verifies it' {
        $result = New-AssignedProfile
        $undo = Undo-TestRun $result
        @($script:Refused) | Should -Be @()
        $writes = Get-RollbackWrite
        @($writes | ForEach-Object Method) | Should -Be @('DELETE', 'DELETE', 'DELETE')
        @($writes[0..1] | Where-Object Path -like "*/$($script:NewId)/assignments/*").Count | Should -Be 2
        $writes[2].Path | Should -BeLike "*/$($script:NewId)"
        $undo.Status | Should -Be 'Completed'
        (Get-CreateItem $undo.Items).verification | Should -Be 'Verified'
        Test-ProfileKept | Should -BeFalse
    }

    It 'previews exactly these writes, and the write policy made from the preview is enough' {
        $result = New-AssignedProfile
        $preview = @(Get-IbrRollbackPreview -RunFolder $result.Run.RunFolder -Catalog $script:Catalog)
        $writes = @((Get-CreateItem $preview).writes)
        $writes.Count | Should -Be 3
        @($writes[0..1] | Where-Object { $_ -like 'DELETE */assignments/*' }).Count | Should -Be 2
        $writes[2] | Should -BeLike "DELETE */$($script:NewId)"
        @((Get-CreateItem $preview).changes | Where-Object { $_ -like 'assignment removed:*' }).Count | Should -Be 2
        Set-IbrGraphWritePolicy -AllowedPattern @(Get-IbrRollbackWritePattern -Preview $preview) -Confirm:$false
        try { $undo = Undo-TestRun $result } finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
        $undo.Status | Should -Be 'Completed'
    }

    It 'works when only the creation is selected' {
        $result = New-AssignedProfile
        $seq = [int](Get-CreateItem @(Get-IbrRollbackPreview -RunFolder $result.Run.RunFolder -Catalog $script:Catalog)).seq
        $undo = Invoke-IbrRestoreRollback -RunFolder $result.Run.RunFolder -Catalog $script:Catalog -Seq $seq -VerifyAttempts 1 -VerifyDelaySeconds 0 -Confirm:$false
        $undo.Status | Should -Be 'Completed'
        Test-ProfileKept | Should -BeFalse
    }

    It 'touches nothing when an assignment does not come from the restore' {
        $result = New-AssignedProfile
        Add-ForeignAssignment
        $preview = Get-CreateItem @(Get-IbrRollbackPreview -RunFolder $result.Run.RunFolder -Catalog $script:Catalog)
        $preview.status | Should -Be 'Error'
        $preview.message | Should -BeLike '*not made by this restore*'
        @($preview.writes).Count | Should -Be 0
        $undo = Undo-TestRun $result
        (Get-CreateItem $undo.Items).status | Should -Be 'Failed'
        (Get-CreateItem $undo.Items).message | Should -BeLike '*not made by this restore*'
        @(Get-RollbackWrite).Count | Should -Be 0
        @(Get-ProfileAssignment).Count | Should -Be 3
        Test-ProfileKept | Should -BeTrue
    }

    It 'keeps the profile when an assignment arrives while the others are removed' {
        $result = New-AssignedProfile
        $script:Extra.Script = { param($Method, $Path) if ($Method -eq 'DELETE' -and $Path -like '*/assignments/*' -and @(Get-ProfileAssignment | Where-Object { $_['id'] -eq 'foreign' }).Count -eq 0) { Add-ForeignAssignment } }
        $undo = Undo-TestRun $result
        (Get-CreateItem $undo.Items).status | Should -Be 'Failed'
        @(Get-ProfileAssignment | ForEach-Object { $_['id'] }) | Should -Be @('foreign')
        Test-ProfileKept | Should -BeTrue
        @(Get-RollbackWrite | Where-Object { $_.Method -eq 'DELETE' -and $_.Path -notlike '*/assignments/*' }).Count | Should -Be 0
    }

    It 'keeps the profile when the removal of an assignment is refused (HTTP <Status>)' -ForEach @(@{ Status = 400 }, @{ Status = 403 }, @{ Status = 500 }) {
        $result = New-AssignedProfile
        $script:Tried = 0
        $script:Extra.Script = { param($Method, $Path) if ($Method -eq 'DELETE' -and $Path -like '*/assignments/*') { $script:Tried++; throw (New-Refusal $Status) } }
        $undo = Undo-TestRun $result
        $undo.Status | Should -Be 'CompletedWithErrors'
        (Get-CreateItem $undo.Items).status | Should -Be 'Failed'
        $script:Tried | Should -Be 1 -Because 'the first refusal stops the rollback and no write is sent twice'
        @($script:Refused) | Should -Be @() -Because 'the deletion of the profile is not sent'
        @(Get-ProfileAssignment).Count | Should -Be 2
        Test-ProfileKept | Should -BeTrue
        @(Get-Content -LiteralPath (Join-Path $result.Run.RunFolder 'journal.jsonl') | ConvertFrom-Json | Where-Object { $_.operation -eq 'UNASSIGN' }).status | Should -Be @('Started', 'Failed')
    }

    It 'does not delete the profile while Intune still returns the assignments, and waits for them to go' -ForEach @(@{ Stale = 100; Expected = 'Failed'; Kept = $true }, @{ Stale = 1; Expected = 'RolledBack'; Kept = $false }) {
        $result = New-AssignedProfile
        $script:Answer = ConvertTo-Json -Depth 9 -InputObject @{ value = @(Get-ProfileAssignment) }
        $script:StaleReads = $Stale; $script:Removed = $false
        $script:Extra.Script = {
            param($Method, $Path)
            if ($Method -eq 'DELETE' -and $Path -like '*/assignments/*') { $script:Removed = $true }
            if ($Method -eq 'GET' -and $script:Removed -and $Path -like '*/assignments' -and $script:StaleReads -gt 0) { $script:StaleReads--; return $script:Answer }
        }
        $undo = Invoke-IbrRestoreRollback -RunFolder $result.Run.RunFolder -Catalog $script:Catalog -VerifyAttempts 3 -VerifyDelaySeconds 0 -Confirm:$false
        (Get-CreateItem $undo.Items).status | Should -Be $Expected
        @($script:Refused) | Should -Be @()
        Test-ProfileKept | Should -Be $Kept
    }

    It 'keeps the profile when its deletion is refused after the removal, and a second rollback ends the work' {
        $result = New-AssignedProfile
        $script:Extra.Script = { param($Method, $Path) if ($Method -eq 'DELETE' -and $Path -notlike '*/assignments/*') { throw (New-Refusal 400) } }
        (Get-CreateItem (Undo-TestRun $result).Items).status | Should -Be 'Failed'
        Test-ProfileKept | Should -BeTrue
        @(Get-ProfileAssignment).Count | Should -Be 0
        $script:Extra.Script = $null
        (Undo-TestRun $result).Status | Should -Be 'Completed'
        Test-ProfileKept | Should -BeFalse
    }

    It 'removes what a restore stopped between two assignments has written' {
        Initialize-RefusingTenant -NoObject
        $script:Posts = 0
        $script:Extra.Script = { param($Method, $Path) if ($Method -eq 'POST' -and $Path -like '*/assignments') { $script:Posts++; if ($script:Posts -eq 2) { throw (New-Refusal 400) } } }
        $result = Invoke-TestRun 'AutopilotProfile' $script:ProfileBackup $script:WithAssignments
        $result.Item.status | Should -Be 'Failed'
        $script:NewId = [string]$result.Item.targetId
        @(Get-ProfileAssignment).Count | Should -Be 1
        $script:Extra.Script = $null
        (Undo-TestRun $result).Status | Should -Be 'Completed'
        @($script:Refused) | Should -Be @()
        Test-ProfileKept | Should -BeFalse
    }

    It 'touches nothing when the journal does not say which assignments the restore made (run of an earlier version)' {
        $result = New-AssignedProfile
        $file = Join-Path $result.Run.RunFolder 'journal.jsonl'
        $lines = @(Get-Content -LiteralPath $file | ForEach-Object { $entry = $_ | ConvertFrom-Json; $entry.PSObject.Properties.Remove('assignmentKeys'); $entry | ConvertTo-Json -Compress -Depth 9 })
        Set-Content -LiteralPath $file -Value $lines -Encoding utf8NoBOM
        $undo = Undo-TestRun $result
        (Get-CreateItem $undo.Items).status | Should -Be 'Failed'
        (Get-CreateItem $undo.Items).message | Should -BeLike '*not made by this restore*'
        @(Get-RollbackWrite).Count | Should -Be 0
        Test-ProfileKept | Should -BeTrue
    }

    It 'never removes an assignment that existed before a restore over an existing profile' {
        Initialize-RefusingTenant
        $list = [Collections.Generic.List[object]]::new(); $list.Add([ordered]@{ id = 'before'; target = [ordered]@{ '@odata.type' = $script:AllDevices } })
        $script:IbrFakeStore.Children["beta $($script:Profiles)/$($script:ProfileId)"] = @{ assignments = $list }
        $result = Invoke-TestRun 'AutopilotProfile' $script:ProfileBackup { param($i) $i.Envelope.object.description = 'Fictitious profile changed.'; & $script:WithAssignments $i }
        @(Get-IbrFakeChild -CollectionPath $script:Profiles -Id $script:ProfileId -Suffix 'assignments').Count | Should -Be 2
        @((Undo-TestRun $result).Items.verification | Select-Object -Unique) | Should -Be @('Verified')
        @(Get-IbrFakeChild -CollectionPath $script:Profiles -Id $script:ProfileId -Suffix 'assignments' | ForEach-Object { $_['id'] }) | Should -Be @('before')
    }

    It 'sends the deletion only for a profile without assignment' {
        Initialize-RefusingTenant -NoObject
        $result = Invoke-TestRun 'AutopilotProfile' $script:ProfileBackup
        $script:AfterRestore = $script:IbrFakeStore.Writes.Count
        (Undo-TestRun $result).Status | Should -Be 'Completed'
        @(Get-RollbackWrite).Count | Should -Be 1
    }

    It 'applies to Autopilot profiles only, and the catalog rule needs a reason and assignments written one by one' {
        @($script:Catalog.types | Where-Object { $_.restore -and $_.restore.PSObject.Properties['unassignBeforeDelete'] } | ForEach-Object key) | Should -Be @('AutopilotProfile')
        $copy = Get-TestType 'DeviceConfiguration' | ConvertTo-Json -Depth 20 | ConvertFrom-Json
        $copy.restore | Add-Member -NotePropertyName unassignBeforeDelete -NotePropertyValue ([pscustomobject]@{ reason = '' }) -Force
        @(Test-IbrRestoreSpec -Type $copy | Where-Object { $_ -like '*unassignBeforeDelete*' }).Count | Should -Be 2
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCD4dYTIqJhQ4KrB
# NaNBb4Gzeyw1YaavHMXudfeW1VwaRaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEICaMkjN0M3XezGgaO+JY+fI9naqL+3WnUSeMVw3Edt8sMA0GCSqG
# SIb3DQEBAQUABIIBgCEV6Xh8qj3+MRqN5YF/4UmOTMiGwR83oCLyQyazCvPh3l+f
# IlNiBGN1iLcPnc9zdZBv2qNX0lUimem9XpzIN4mvX8qMR2hPZP/9Jw8FDGvokNbo
# iilFP+XY6+3+9+8Oje7JkhSh6szCBiwb8B6c55wfRCb3FZx9CYdbTEi+oCaE6Ucc
# EeCnqOMbf47HTn0FrTK0V3oVjAOMJsJJenQZP1qwxEsgQ/cc1hDMTz1WBbRAZGr+
# pRIHat0rTziA4I9yeLYkT2f77cK4S+E5+IJRSXlOuWpJAfKbcZmcOTCiyB2EFAy1
# 5UHxK/iWbd/YtpqBZaRIOkTCnNLZ5TOR0kkHyh8Jcx2vLgiSL4lVBCD0e/BSj9HG
# mtqe13YDUj7DKfPTTWlQzogt1Rybgm08IxivUz3nRmwnK+NM8p1OBuoBSzSWuL7d
# j2h0JYiNjSggXrE4eSuww1BTyv1rzyaWYqz7lv8ZTR68/p2W5QexjwwF7SH0b7FE
# Q1oHBLPUya3Hf4OPZaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MzFaMC8GCSqGSIb3DQEJBDEiBCBnsHPtaTL0L24Q4ntVJd3OYWvB+XrqWt0vsf26
# h4qiozANBgkqhkiG9w0BAQEFAASCAgCjctGzOL7Le5zwLjzHpVle7RUeGRN62tp4
# On3+v/KuvxCFZB7ioGDKsgXCHpjeXBBXrgUCv5CAKnYStRfGkWRmWNDx7jSuGEY/
# PN5BmlWIo1vd/qfxgrnsUcdGrLGLpGQXxrsEOgGcJ/hTcLuxwyybsbQF5ZUuLCsy
# +QrJG6RB9mn3UKConflCRZfF2NmEyoUAOUhmd2Oad4+w9DijMcgvGct1hIGo4j9v
# o4QySRRo8NwemE63PGL/bg5vvCQeBlTrLOHbwAknbXLsv+4WOXjRArAlWClaTCU4
# 4uPHqu4xFtjAXa4CJdFBgk7pEl3vAnEsDT+EhApu9l1qJL7u/AVLrr8EKQEZh50J
# IaQjynDOY4j5ozeKGro8+4L0agz4xNXaiMq0s+vaHc+nGAgDvlFOjf6gnr7XDjTr
# yTBfbkLLnaKf5y9a93+bCL2XR5FThl9dufOhK8/w9QhuqLTa3urF1g4zOJacTZaf
# hSelOwTZdntdyICZMXr73Fh6VUbD+VFziIbbbWGwwlYcdjZuUjcpJoqZrRAcdwWJ
# t+o6mYBxbeAa/lqbmcpsrxsxc3Otr+weTk8W7MvxTynJZpfuPyG9H28BnvgDGCUq
# H9zD7smNTEQc/TbcS1Q8JcNmRTgalLD5KO8tZArkXQKgknSlBliYmKzzkiG7vAb3
# Tzi4ESg9NA==
# SIG # End signature block
