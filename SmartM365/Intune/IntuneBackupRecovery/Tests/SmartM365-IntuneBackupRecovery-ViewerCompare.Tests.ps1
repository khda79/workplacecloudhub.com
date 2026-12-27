#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the comparison of two backups in the viewer: states, values side by side,
    secret values never shown, other tenant, report. Backups and secrets are invented.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($file in 'Gui.Masking', 'Viewer.Menu', 'Viewer.Data', 'Viewer.Detail', 'Viewer.Compare') { . (Join-Path $script:AppRoot "UI\SmartM365.IntuneBackupRecovery.$file.ps1") }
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
        $script:Comparison.Rows.Count | Should -Be 43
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
        $other.Notes -join ' ' | Should -Match '39 type\(s\) were saved in one of the two backups only'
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
    It 'filters with <Show>' -ForEach @(@{ Show = 'Differences'; Count = 6 }, @{ Show = 'Changed'; Count = 4 }, @{ Show = 'Added'; Count = 1 }, @{ Show = 'Removed'; Count = 1 }, @{ Show = 'Same'; Count = 37 }, @{ Show = 'Not compared'; Count = 0 }, @{ Show = 'All objects'; Count = 43 }) {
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBZt+b68I0W8Kmb
# 8VF+RxIgic+a3PYOmUP72WmhoIHCjqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIEHKHbEf/prMzq0m0wR5YwCpURwkTmYiwVa+IUOkwxFjMA0GCSqG
# SIb3DQEBAQUABIIBgIHtAaa2RmCaQv1c1s18aEwRdnW7M/jZBPrs03m/Xh37xSK0
# PN9FJUrU4Yuyo5Cppwp6DTYwQZ6HCGXmeQMHGej8QMgmLk2h9mYpQj1v2WNJv9t7
# Rf3DWBD7iSQmlQJ22v0TgjoLMFi7QqqTQi8DSS/JBdAk6evKvEWSopY8QKTLjsc5
# /0dX/AmJvP1v8iAH7RQ1aPZnz0RDycad1rv4H4mIpCVJqdJbgnVICWtXIkh/SUo2
# f6J8cAG+1MImavmd3EXPWYr7NTKKyp1L1AThw2XGjMvnJdJxeX3w8ljR4CxG6yic
# 6aseTBLeIiQcn7xgxP56j/X+k6YjgjfPlWt/LjJ87WuvqADasUJuBpe/W3Lm3Ix8
# Dt4nQMdQb4U3DyrVF809MESR2faW/jGN8nfZbJEZLOPZXW8zOZXwczBR+soNpu8C
# BJKGIuDBpQaw3ZkaTybej9/Ifc5bkptcNtobTOmHITwIwi2y63ScUzbRnEbuHC/2
# MbmBhSo0pUjU74666qGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTlaMC8GCSqGSIb3DQEJBDEiBCA3k+Ecvpa5V7BKbjkLcv7pnXDIFZ45RBOczN6D
# 56eYojANBgkqhkiG9w0BAQEFAASCAgBDMsvLRfolfl3971TZodL5YFXigA9gAApH
# LMe4hUxqQQJWMp8JfNMue5IwXn1WrQFCtX2qk8vfOqZH4vC7fi/whLo01ZL+d/Ok
# DObi6aZwlV/Kl07Yd9jgpfik3EHMjpPSRsXV54ZmCTI3qziyMbtrcPWde2pL/NWb
# D2rWBULnhbLzojADgJ1755CcCXGxWTkgWU+ebBoxz0i2eHcPYYH1+mmy/D/Apt3v
# d6KXQpWV2i9AeociJ5YzqBC60gFNaeuB1pOORbo74VwQJrRdgm7GViV8KWVJ118X
# h80nmHOhGm8QAT/urWWBTgGRniKXUGcSvh5kw+AzSqMsRcrCG6VsLW6mtKRM7u12
# ESCZ9/AHfOTWfZzSOD0EBpML2EdRnI3s7CLfbZuySMphJ6hTA2AxBO/6eTt3wuUb
# cy6y4JmjgbGbgbIhYyzRnJ4hlvAnTTYbAqCzVaPYZNGgaS05c/ROK6IXQhaZEbQ8
# sx7wnCpoebSqpzmXgl5b2oNx1YafPjr3HLNGZBn69X18SKETVf9cAC5Xm/Sd0FJf
# yXJf/Aog2rYRovO4isR7SllvOKxo8Qpxva5UevTOpTb7WM6Iq4o3zxBARkWd0yR1
# h3ceEyzqB41wwx1g0zfTZh4qva07ZiihOOpA9cQTJ2WEqrrXcbvrZGDKAry+OgTZ
# D4lFeCLDGQ==
# SIG # End signature block
