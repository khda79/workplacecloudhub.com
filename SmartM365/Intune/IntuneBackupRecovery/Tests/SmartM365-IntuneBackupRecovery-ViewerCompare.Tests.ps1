#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the comparison of two backups in the viewer: states, values side by side,
    secret values never shown, other tenant, report. Backups and secrets are invented.

.VERSION
    1.0.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($file in 'Gui.Masking', 'Viewer.Menu', 'Viewer.Data', 'Viewer.Detail', 'Viewer.Compare') { . (Join-Path $script:AppRoot "SmartM365.IntuneBackupRecovery.$file.ps1") }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    $script:Catalog = Initialize-IbrViewerEngine -AppRoot $script:AppRoot
    Set-IbrLogSink -Sink { param($Line) [void]$Line } -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Tenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:OtherTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:SecretBefore = 'FakeOmaSecret-7Q2x-NotReal'
    $script:SecretAfter = 'FakeOmaSecret-Changed-NotReal'
    $script:Work = Join-Path $TestDrive 'work'

    function New-TestPassword { $secure = [Security.SecureString]::new(); foreach ($character in 'Correct-Horse-Battery-42'.ToCharArray()) { $secure.AppendChar($character) }; $secure }
    function New-TestBackup([string]$Name, [scriptblock]$Change, [string]$TenantId = $script:Tenant, [datetime]$Time = [datetime]::UtcNow, [switch]$Encrypted, [string[]]$Type = @()) {
        Initialize-IbrFakeWritableGraph
        # The fixture refuses one list: a complete backup is wanted here.
        $script:IbrFakeStore.Errors.Clear()
        if ($Change) { & $Change $script:IbrFakeStore }
        Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
        $types = @(Select-IbrCatalogType -Catalog $script:Catalog | Where-Object { -not $Type.Count -or $_.key -in $Type })
        $protection = if ($Encrypted) { @{ Protection = (New-IbrPasswordProtection -Password (New-TestPassword) -Iterations 100000); IncludeSecrets = $true } } else { @{} }
        return (Invoke-IbrBackup -Catalog $script:Catalog -Types $types -BackupRoot (Join-Path $TestDrive $Name) -TenantId $TenantId -TenantDisplayName "Tenant $Name" -Timestamp $Time @protection).Path
    }
    function Get-TestRow([psobject]$Comparison, [string]$Name) { @($Comparison.Rows | Where-Object Name -Like "*$Name*")[0] }
    function Get-TestSheet([psobject]$Comparison, [string]$Name, [switch]$ShowContent, [switch]$All) { Get-IbrViewerCompareDetail -Comparison $Comparison -Index (Get-TestRow $Comparison $Name).Index -ShowContent:$ShowContent -All:$All }

    $change = {
        param($Store)
        $configurations = $Store.Collections['beta /deviceManagement/deviceConfigurations']
        $oma = $configurations['dc000001-3a4b-4c5d-8e9f-0a1b2c3d4ea1']
        $oma['displayName'] = 'Contoso OMA renamed'
        # One setting added in front: the others only move.
        $oma['omaSettings'] = @(@{ '@odata.type' = '#microsoft.graph.omaSettingInteger'; displayName = 'Added first'; omaUri = './Device/Vendor/MSFT/A'; value = 5 }) + @($oma['omaSettings'])
        $oma['roleScopeTagIds'] = @('0', '1')
        $Store.Secrets['4f2a8c1e-0000-4a00-8000-secretref0001'] = 'FakeOmaSecret-Changed-NotReal'
        Set-IbrFakeChildList -ItemKey 'beta /deviceManagement/deviceConfigurations/dc000001-3a4b-4c5d-8e9f-0a1b2c3d4ea1' -Suffix 'assignments' -Values @(@{ target = @{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' } })
        $Store.Collections['beta /deviceManagement/deviceManagementScripts']['95000001-e4f5-4a6b-97c8-d9e0f1a2b301']['scriptContent'] = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("Write-Output 'another wallpaper'"))
        (Get-IbrFakeChildList -ItemKey 'beta /deviceManagement/configurationPolicies/5c000001-7d8e-4f90-a1b2-c3d4e5f6a701' -Suffix 'settings')[0]['settingInstance']['simpleSettingValue']['value'] = 'https://new.contoso.example'
        $permission = $Store.Collections['beta /deviceManagement/roleDefinitions']['c1000002-1a2b-4c3d-8e4f-5a6b7c8d9e02']
        foreach ($name in 'permissions', 'rolePermissions') { $permission[$name][0]['resourceActions'][0]['allowedResourceActions'] = @('Microsoft.Intune_Organization_Read', 'Microsoft.Intune_MobileApps_Read', 'Microsoft.Intune_MobileApps_Delete'); $permission[$name][0]['actions'] = $permission[$name][0]['resourceActions'][0]['allowedResourceActions'] }
        $Store.Collections['beta /deviceManagement/roleAssignments']['c2000001-1a2b-4c3d-8e4f-5a6b7c8d9e01']['members'] = @('a1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02')
        $Store.Collections['beta /deviceManagement/deviceCategories'].Remove('c6000001-1a2b-4c3d-8e4f-5a6b7c8d9e01')
        $Store.Collections['beta /deviceManagement/deviceCategories']['c6000009-1a2b-4c3d-8e4f-5a6b7c8d9e09'] = @{ id = 'c6000009-1a2b-4c3d-8e4f-5a6b7c8d9e09'; displayName = 'Contoso Meeting room'; description = 'New one' }
    }
    $now = [datetime]::UtcNow
    $script:FirstPath = New-TestBackup 'first' $null -Time $now.AddDays(-7) -Encrypted
    $script:SecondPath = New-TestBackup 'second' $change -Time $now -Encrypted
    $script:OtherPath = New-TestBackup 'other' $change -TenantId $script:OtherTenant -Time $now
    $script:PartialPath = New-TestBackup 'partial' $null -Time $now -Type 'DeviceCategory', 'PowerShellScript'
    Disable-IbrViewerNetwork
    function Get-TestHash { @(Get-ChildItem -LiteralPath $TestDrive -Recurse -File | Where-Object FullName -NotLike '*\work\*' | Sort-Object FullName | ForEach-Object { '{0}|{1}|{2:o}' -f $_.FullName, (Get-FileHash -LiteralPath $_.FullName).Hash, $_.LastWriteTimeUtc }) -join "`n" }
    $script:HashBefore = Get-TestHash
    $script:Comparison = Open-IbrViewerComparison -FirstPath $script:FirstPath -SecondPath $script:SecondPath -Catalog $script:Catalog -FirstPassword (New-TestPassword) -SecondPassword (New-TestPassword)
}

Describe 'Comparison: state of the objects' {
    It 'says <State> for <Name>' -ForEach @(
        @{ Name = 'Contoso OMA'; State = 'Changed' }, @{ Name = 'Contoso set wallpaper'; State = 'Changed' }, @{ Name = 'Contoso Edge baseline'; State = 'Changed' }
        @{ Name = 'Contoso Kiosk'; State = 'Removed' }, @{ Name = 'Contoso Meeting room'; State = 'Added' }, @{ Name = 'Contoso clear temp'; State = 'Same' }
    ) { (Get-TestRow $script:Comparison $Name).State | Should -Be $State }

    It 'finds no other difference, and lists every object' {
        @($script:Comparison.Rows | Where-Object Different).Count | Should -Be 6
        $script:Comparison.Rows.Count | Should -Be 42
        @($script:Comparison.Rows | Where-Object { $_.Menu -eq 'Other' }).Count | Should -Be 0
        $script:Comparison.SameTenant | Should -BeTrue
        $script:Comparison.Notes | Should -BeNullOrEmpty
    }

    It 'shows the two names of a renamed object, paired by its id' {
        $row = Get-TestRow $script:Comparison 'Contoso OMA'
        $row.Name | Should -Be 'Contoso OMA custom -> Contoso OMA renamed'
        $row.MatchedBy | Should -Be 'Id'
    }
}

Describe 'Comparison: values side by side' {
    It 'shows the old and the new value of a setting named by its definition' {
        $lines = @((Get-TestSheet $script:Comparison 'Contoso Edge baseline').Properties)
        $lines.Count | Should -Be 1
        $lines[0].State | Should -Be 'Changed'
        $lines[0].Property | Should -Be 'device_vendor_msft_policy_config_microsoft_edge_homepage'
        $lines[0].First | Should -Be 'https://intranet.contoso.example'
        $lines[0].Second | Should -Be 'https://new.contoso.example'
    }

    It 'does not call the next settings changed when one is added in front, nor a list in another order' {
        $lines = @((Get-TestSheet $script:Comparison 'Contoso OMA' -ShowContent).Properties)
        @($lines | Where-Object { "$($_.First)$($_.Second)" -match 'Browser/Proxy|proxy\.contoso' }).Count | Should -Be 0
        @($lines | Where-Object State -EQ 'Added' | Where-Object Second -EQ './Device/Vendor/MSFT/A').Count | Should -Be 1
        @($lines | Where-Object Property -Match 'scope tag').Count | Should -Be 0
        @($lines | Where-Object { $_.State -eq 'Changed' -and $_.Property -eq 'Display name' }).Count | Should -Be 1
    }

    It 'shows the unchanged lines only when they are asked for' {
        @((Get-TestSheet $script:Comparison 'Contoso Edge baseline' -All).Properties | Where-Object State -EQ 'Same').Count | Should -BeGreaterThan 2
        (Get-TestSheet $script:Comparison 'Contoso clear temp').Message | Should -Match 'the same'
    }

    It 'hides a changed script until its content is asked for, and says that it changed' {
        $line = @((Get-TestSheet $script:Comparison 'Contoso set wallpaper').Properties)
        $line.Count | Should -Be 1
        $line[0].State | Should -Be 'Changed'
        $line[0].First | Should -Match '^\(content hidden, \d+ characters\)$'
        $line[0].Second | Should -Match '^\(content hidden, \d+ characters\)$'
        $shown = @((Get-TestSheet $script:Comparison 'Contoso set wallpaper' -ShowContent).Properties)
        $shown[0].Second | Should -Be "Write-Output 'another wallpaper'"
        $shown[0].First | Should -Match 'Write-Output'
    }

    It 'lists the properties of an object that is on one side only' {
        $added = @((Get-TestSheet $script:Comparison 'Contoso Meeting room').Properties)
        $removed = Get-TestSheet $script:Comparison 'Contoso Kiosk'
        ($added | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.State, $_.Property, $_.First, $_.Second }) -join ';' | Should -Be 'Added|Display name||Contoso Meeting room;Added|Description||New one'
        @($removed.Properties)[0].First | Should -Be 'Contoso Kiosk'
        @($removed.Properties | Where-Object Second).Count | Should -Be 0
        @($script:Comparison.Rows | Where-Object State -In 'Added', 'Removed').Count | Should -Be 2
    }

    It 'compares the assignments by target' {
        $lines = @((Get-TestSheet $script:Comparison 'Contoso OMA').Assignments)
        ($lines | ForEach-Object { '{0}:{1}' -f $_.State, $_.Target }) -join '|' | Should -Be 'Removed:Contoso-Devices-Pilot|Added:All devices'
        @((Get-TestSheet $script:Comparison 'Contoso set wallpaper').Assignments).State | Should -Be 'Same'
    }

    It 'shows a role by permission, member and scope, once each' {
        $lines = @((Get-TestSheet $script:Comparison 'Contoso Site Operator').Properties)
        ($lines | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.State, $_.Property, $_.First, $_.Second }) -join ';' | Should -Be ('Changed|Permission > Mobile apps|Read|Delete, Read;' +
            'Changed|Role assignment > Contoso Paris operators > Members|Contoso-Paris-Admins (a1000001-6b7c-4d8e-9fa0-1b2c3d4e5f01)|Contoso-Devices-Pilot (a1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02)')
    }

    It 'reports a content changed under the same assignment' {
        $assignment = { param($day) [pscustomobject]@{ target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' }; runSchedule = [pscustomobject]@{ interval = $day } } }
        $first = & $assignment 1; $second = & $assignment 2
        $set = Compare-IbrAssignmentSet -Expected @($first) -Actual @($second)
        $lines = @(Compare-IbrViewerAssignment -First ([pscustomobject]@{ Assignments = @($first) }) -Second ([pscustomobject]@{ Assignments = @($second) }) -Difference @($set.changed | ForEach-Object { "assignment changed: $_" }))
        $lines.Count | Should -Be 1
        $lines[0].State | Should -Be 'Changed'
        $lines[0].Detail | Should -Match 'interval'
    }

    It 'never leaves a changed object without an explanation' {
        foreach ($row in @($script:Comparison.Rows | Where-Object State -EQ 'Changed')) {
            $sheet = Get-IbrViewerCompareDetail -Comparison $script:Comparison -Index $row.Index
            (@($sheet.Properties).Count + @($sheet.Assignments | Where-Object State -NE 'Same').Count) | Should -BeGreaterThan 0 -Because $row.Name
        }
    }

    It 'sees two values exchanged between two named elements' {
        $make = { param($a, $b) [pscustomobject]@{ list = @([pscustomobject]@{ name = 'one'; value = $a }, [pscustomobject]@{ name = 'two'; value = $b }) } }
        @(Compare-IbrViewerObject -First (& $make 1 2) -Second (& $make 2 1) | Where-Object State -EQ 'Changed').Count | Should -Be 2
    }
}

Describe 'Comparison: secret values' {
    It 'says that a secret changed, without its value or its fingerprint' {
        $lines = @((Get-TestSheet $script:Comparison 'Contoso OMA' -ShowContent).Properties | Where-Object First -Match 'secret value')
        $lines.Count | Should -Be 1
        $lines[0].State | Should -Be 'Changed'
        $lines[0].First | Should -Be '(secret value, hidden)'
        $lines[0].Second | Should -Be '(secret value, hidden)'
    }

    It 'keeps no secret value anywhere in the comparison' {
        $text = [Management.Automation.PSSerializer]::Serialize($script:Comparison, 12)
        $text.Length | Should -BeGreaterThan 50000
        $text | Should -Not -Match ([regex]::Escape($script:SecretBefore))
        $text | Should -Not -Match ([regex]::Escape($script:SecretAfter))
        $text | Should -Not -Match '[0-9A-F]{64}'
    }

    It 'does not call two objects the same when only their saved secret changed' {
        $path = New-TestBackup 'secretonly' { param($Store) $Store.Secrets['4f2a8c1e-0000-4a00-8000-secretref0001'] = 'FakeOmaSecret-Changed-NotReal' } -Encrypted
        Disable-IbrViewerNetwork
        $only = Open-IbrViewerComparison -FirstPath $script:FirstPath -SecondPath $path -Catalog $script:Catalog -FirstPassword (New-TestPassword) -SecondPassword (New-TestPassword)
        @($only.Rows | Where-Object Different | ForEach-Object Name) | Should -Be 'Contoso OMA custom'
        $only.Engine.items | Where-Object status -EQ 'Changed' | ForEach-Object differences | Should -Be 'secret value changed: ./Device/Vendor/MSFT/Contoso/Token'
        Remove-Item -LiteralPath (Join-Path $TestDrive 'secretonly') -Recurse
    }

    It 'calls an equal secret the same' {
        $same = Open-IbrViewerComparison -FirstPath $script:FirstPath -SecondPath $script:FirstPath -Catalog $script:Catalog -FirstPassword (New-TestPassword) -SecondPassword (New-TestPassword)
        @($same.Rows | Where-Object Different).Count | Should -Be 0
    }
}

Describe 'Comparison: limits said to the user' {
    It 'compares two tenants by name and does not compare their assignments' {
        $other = Open-IbrViewerComparison -FirstPath $script:PartialPath -SecondPath $script:OtherPath -Catalog $script:Catalog
        $other.SameTenant | Should -BeFalse
        $row = Get-TestRow $other 'Contoso set wallpaper'
        $row.MatchedBy | Should -Be 'Name'
        @((Get-IbrViewerCompareDetail -Comparison $other -Index $row.Index).Assignments | ForEach-Object State | Sort-Object -Unique) | Should -Be 'Not compared'
        $other.Notes -join ' ' | Should -Match 'different tenants'
        $other.Notes -join ' ' | Should -Match '38 type\(s\) were saved in one of the two backups only'
    }

    It 'says when the first backup is the newer one' {
        $other = Open-IbrViewerComparison -FirstPath $script:SecondPath -SecondPath $script:FirstPath -Catalog $script:Catalog -FirstPassword (New-TestPassword) -SecondPassword (New-TestPassword)
        $other.Notes -join ' ' | Should -Match 'newer than the second'
        (Get-TestRow $other 'Contoso Kiosk').State | Should -Be 'Added'
    }

    It 'never says Same nor Removed for a damaged object' {
        $copy = Join-Path $TestDrive 'work\damaged'
        Copy-Item -LiteralPath $script:PartialPath -Destination $copy -Recurse
        $file = @(Get-ChildItem -LiteralPath (Join-Path $copy 'PowerShellScript') -Filter '*.json' | Where-Object Name -NotLike '*.assignments.json')[0].FullName
        [IO.File]::AppendAllText($file, ' ')
        $damaged = Open-IbrViewerComparison -FirstPath $script:PartialPath -SecondPath $copy -Catalog $script:Catalog
        $row = Get-TestRow $damaged 'Contoso set wallpaper'
        $row.State | Should -Be 'Not compared'
        $row.Different | Should -BeTrue
        (Get-IbrViewerCompareDetail -Comparison $damaged -Index $row.Index).Message | Should -Not -BeNullOrEmpty
        $damaged.Notes -join ' ' | Should -Match 'integrity check of the second backup failed'
    }
}

Describe 'Comparison: pairing by name' {
    It 'pairs a name only when it is unique on both sides, whatever its case' {
        function New-TestSource([string]$TenantId, [string[]]$Name) {
            $number = 0
            $items = @(foreach ($text in $Name) { $number++; [pscustomobject]@{ TypeKey = 'DeviceCategory'; SourceId = "$TenantId-$number"; DisplayName = $text; File = "$TenantId/$number.json"; Problems = @(); Assignments = @(); Envelope = [pscustomobject]@{ ibr = [pscustomobject]@{ typeKey = 'DeviceCategory' }; object = [pscustomobject]@{ displayName = $text } } } })
            [pscustomobject]@{ Path = $TenantId; Items = $items; Manifest = [pscustomobject]@{ tenantId = $TenantId; createdUtc = '2026-12-01T00:00:00Z' } }
        }
        $result = Compare-IbrBackupSource -Reference (New-TestSource 'a' 'One', 'Twin', 'Twin', 'Left') -Difference (New-TestSource 'b' 'ONE', 'Twin', 'Right') -Catalog $script:Catalog
        ($result.items | ForEach-Object { '{0}:{1}:{2}' -f $_.status, $_.displayName, $_.pairedBy }) -join '|' | Should -Be 'Changed:One:matchKey|OnlyInDifference:Right:|OnlyInDifference:Twin:|OnlyInReference:Left:|OnlyInReference:Twin:|OnlyInReference:Twin:'
    }
}

Describe 'Comparison: filter, report and read only' {
    It 'filters with <Show>' -ForEach @(@{ Show = 'Differences'; Count = 6 }, @{ Show = 'Changed'; Count = 4 }, @{ Show = 'Added'; Count = 1 }, @{ Show = 'Removed'; Count = 1 }, @{ Show = 'Same'; Count = 36 }, @{ Show = 'Not compared'; Count = 0 }, @{ Show = 'All objects'; Count = 42 }) {
        @(Select-IbrViewerCompareRow -Row $script:Comparison.Rows -Show $Show).Count | Should -Be $Count
    }

    It 'filters by menu and by text' {
        @(Select-IbrViewerCompareRow -Row $script:Comparison.Rows -Menu 'Devices' -SubMenu 'Device categories').Count | Should -Be 2
        @(Select-IbrViewerCompareRow -Row $script:Comparison.Rows -Text 'kiosk').Count | Should -Be 1
    }

    It 'writes a report without any value, in a new folder' {
        [void][IO.Directory]::CreateDirectory($script:Work)
        $report = Save-IbrViewerCompareReport -Comparison $script:Comparison -Folder $script:Work
        Split-Path -Path (Split-Path -Path $report.Html -Parent) -Parent | Should -Be $script:Work
        foreach ($path in $report.Html, $report.Json) {
            $text = [IO.File]::ReadAllText($path)
            $text | Should -Match 'Contoso Kiosk'
            $text | Should -Not -Match 'FakeOmaSecret|new\.contoso\.example|another wallpaper'
        }
    }

    It 'refuses to write a report inside a backup' {
        { Save-IbrViewerCompareReport -Comparison $script:Comparison -Folder $script:OtherPath } | Should -Throw '*belongs to a backup*'
        { Save-IbrViewerCompareReport -Comparison $script:Comparison -Folder (Join-Path $script:OtherPath 'DeviceCategory') } | Should -Throw '*belongs to a backup*'
    }

    It 'changes no file of the backups' { Get-TestHash | Should -BeExactly $script:HashBefore }
}
