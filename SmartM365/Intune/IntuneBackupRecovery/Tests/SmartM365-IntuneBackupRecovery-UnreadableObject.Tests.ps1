#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of a backup that holds one object the tool cannot read, although its hash is
    right: the object is reported and blocked, every other object stays usable when the backup is
    opened, planned, compared and shown in the viewer. The Graph transport is simulated.

.VERSION
    1.1.0
#>

BeforeDiscovery {
    # Text of the object file made from the valid envelope ($e). Content: $true when the object itself can still be shown.
    $cases = @(
        @{ Name = 'without typeKey'; Content = $true; Make = { param($e) $e.ibr.PSObject.Properties.Remove('typeKey'); $e } }
        @{ Name = 'with an empty typeKey'; Content = $true; Make = { param($e) $e.ibr.typeKey = $null; $e } }
        @{ Name = 'with the typeKey of another type'; Content = $true; Make = { param($e) $e.ibr.typeKey = 'ScopeTag'; $e } }
        @{ Name = 'without sourceId'; Content = $false; Make = { param($e) $e.ibr.PSObject.Properties.Remove('sourceId'); $e } }
        @{ Name = 'with an empty sourceId'; Content = $false; Make = { param($e) $e.ibr.sourceId = ''; $e } }
        @{ Name = 'without the id of the object'; Content = $true; Make = { param($e) $e.object.PSObject.Properties.Remove('id'); $e } }
        @{ Name = 'without any identity'; Content = $false; Make = { param($e) foreach ($n in 'sourceId', 'displayName', 'typeKey') { $e.ibr.PSObject.Properties.Remove($n) }; foreach ($n in 'id', 'displayName') { $e.object.PSObject.Properties.Remove($n) }; $e } }
        @{ Name = 'without ibr'; Content = $false; Make = { param($e) $e.PSObject.Properties.Remove('ibr'); $e } }
        @{ Name = 'with ibr null'; Content = $false; Make = { param($e) $e.ibr = $null; $e } }
        @{ Name = 'with ibr as text'; Content = $false; Make = { param($e) $e.ibr = 'text'; $e } }
        @{ Name = 'without object'; Content = $false; Make = { param($e) $e.PSObject.Properties.Remove('object'); $e } }
        @{ Name = 'with object null'; Content = $false; Make = { param($e) $e.object = $null; $e } }
        @{ Name = 'with object as a list'; Content = $false; Make = { param($e) $e.object = @(1, 2); $e } }
        @{ Name = 'without references'; Content = $false; Make = { param($e) $e.ibr.PSObject.Properties.Remove('references'); $e } }
        @{ Name = 'with references as text'; Content = $false; Make = { param($e) $e.ibr.references = 'text'; $e } }
        @{ Name = 'with a reference without id'; Content = $false; Make = { param($e) $e.ibr.references = @([pscustomobject]@{ kind = 'ScopeTag'; path = 'roleScopeTagIds[0]' }); $e } }
        @{ Name = 'with a null reference'; Content = $false; Make = { param($e) $e.ibr.references = @($null); $e } }
        @{ Name = 'without flags'; Content = $false; Make = { param($e) $e.ibr.PSObject.Properties.Remove('flags'); $e } }
        @{ Name = 'without secretsNotExported'; Content = $false; Make = { param($e) $e.ibr.PSObject.Properties.Remove('secretsNotExported'); $e } }
        @{ Name = 'without assignmentsFile'; Content = $false; Make = { param($e) $e.ibr.PSObject.Properties.Remove('assignmentsFile'); $e } }
        @{ Name = 'holding null'; Content = $false; Text = 'null' }
        @{ Name = 'holding a list'; Content = $false; Text = '[]' }
        @{ Name = 'holding a text'; Content = $false; Text = '"text"' }
        @{ Name = 'holding a number'; Content = $false; Text = '42' }
        @{ Name = 'holding an empty object'; Content = $false; Text = '{}' }
        @{ Name = 'that is empty'; Content = $false; Text = '' }
        @{ Name = 'cut in the middle'; Content = $false; Text = '{"ibr":{"typeKey":' }
    )
    $assignmentCases = @(
        @{ Name = 'null'; Text = 'null' }, @{ Name = 'an empty object'; Text = '{}' }, @{ Name = 'a list'; Text = '[]' }, @{ Name = 'an empty file'; Text = '' }, @{ Name = 'a cut file'; Text = '{"assignments":[' }
        @{ Name = 'assignments null'; Text = '{"assignments":null}' }, @{ Name = 'assignments as text'; Text = '{"assignments":"x"}' }
        @{ Name = 'a null assignment'; Text = '{"assignments":[null]}' }, @{ Name = 'an assignment as text'; Text = '{"assignments":["x"]}' }, @{ Name = 'an assignment without target'; Text = '{"assignments":[{"id":"x"}]}' }
    )
}

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($file in 'UI\SmartM365.IntuneBackupRecovery.Gui.Masking.ps1', 'UI\SmartM365.IntuneBackupRecovery.Viewer.Menu.ps1', 'UI\SmartM365.IntuneBackupRecovery.Viewer.Data.ps1', 'UI\SmartM365.IntuneBackupRecovery.Viewer.Detail.ps1', 'Tests\SmartM365-IntuneBackupRecovery-TestHelpers.ps1') { . (Join-Path $script:AppRoot $file) }
    $script:Catalog = Initialize-IbrViewerEngine -AppRoot $script:AppRoot
    Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Compare.psm1') -Force
    $script:LogLines = [Collections.Generic.List[string]]::new()
    Set-IbrLogSink -Sink { param($Line) $script:LogLines.Add([string]$Line) } -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0 -SleepMultiplier 0
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:TargetGroups = @(
        @{ id = 'b2000001-0000-4000-8000-000000000001'; displayName = 'Contoso-Paris-Admins'; mailNickname = 'contoso-paris-admins'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() },
        @{ id = 'b2000002-0000-4000-8000-000000000002'; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'contoso-devices-pilot'; securityEnabled = $true; mailEnabled = $false; groupTypes = @('DynamicMembership') }
    )
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    Initialize-IbrFakeWritableGraph
    $script:Types = @(Select-IbrCatalogType -Catalog $script:Catalog -Key @('AppCategory', 'ScopeTag', 'AssignmentFilter', 'PowerShellScript', 'SettingsCatalogPolicy', 'WindowsUpdateRing'))
    $script:Good = (Invoke-IbrBackup -Catalog $script:Catalog -Types $script:Types -BackupRoot (Join-Path $TestDrive 'good') -TenantId $script:SourceTenant).Path
    $script:Count = 0

    function Copy-TestBackup { $script:Count++; $copy = Join-Path $TestDrive "copy$($script:Count)"; Copy-Item -LiteralPath $script:Good -Destination $copy -Recurse; return $copy }
    # Writes a file of a backup and its right hash in the manifest.
    function Set-TestFile([string]$Backup, [string]$Relative, [string]$Text) {
        $path = Join-Path $Backup $Relative
        [IO.File]::WriteAllText($path, $Text)
        $manifestPath = Join-Path $Backup 'manifest.json'
        $manifest = Read-IbrJsonFile -Path $manifestPath
        $known = @($manifest.files | Where-Object { $_.path -eq $Relative })
        if ($known.Count) { $known[0].sha256 = Get-IbrFileSha256 -Path $path } else { $manifest.files = @($manifest.files) + @([pscustomobject]@{ path = $Relative; sha256 = (Get-IbrFileSha256 -Path $path); size = $Text.Length }) }
        Save-IbrJsonFile -Path $manifestPath -InputObject $manifest -Confirm:$false
    }
    function Get-TestPlan($Source, [string]$Mode = 'MissingOnly') {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $map = New-IbrReferenceMap -Source $Source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types $script:Types) -TargetTenantId $script:TargetTenant
        return (New-IbrRestorePlan -Source $Source -Catalog $script:Catalog -Map $map -Mode $Mode -TargetEnvironment Test -AllowUnvalidatedTypes)
    }
    function Get-TestAction($Plan, [string]$Except) { return @($Plan.items | Where-Object { $_.file -ne $Except } | Sort-Object file | ForEach-Object { '{0}={1}' -f $_.file, $_.action }) -join "`n" }

    $script:GoodSource = Open-IbrBackupSource -Path $script:Good -Catalog $script:Catalog
    $script:GoodPlan = Get-TestPlan $script:GoodSource
    # An object no other object refers to, with an assignments file.
    $script:Victim = @($script:GoodSource.Items | Where-Object { $_.TypeKey -eq 'PowerShellScript' -and @($_.Assignments).Count -gt 0 })[0]
    $script:File = [string]$script:Victim.File
}

AfterAll { Clear-IbrFakeGraph; Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false }

Describe 'An object file <Name>, with the right hash' -ForEach $cases {
    BeforeAll {
        $script:Backup = Copy-TestBackup
        $text = if ($Make) { ConvertTo-IbrJson -InputObject (& $Make (Read-IbrJsonFile -Path (Join-Path $script:Backup $script:File))) } else { $Text }
        Set-TestFile $script:Backup $script:File $text
        $script:LogLines.Clear()
        $script:Source = $null
        try { $script:Source = Open-IbrBackupSource -Path $script:Backup -Catalog $script:Catalog } catch { $script:OpenError = $_ }
        $script:Item = if ($script:Source) { @($script:Source.Items | Where-Object File -eq $script:File)[0] }
    }

    It 'is reported, and the backup opens with every other object' {
        $script:Source | Should -Not -BeNullOrEmpty -Because "the opening must not stop: $script:OpenError"
        $script:Source.Items.Count | Should -Be $script:GoodSource.Items.Count
        @($script:Source.Items | Where-Object { $_.Problems.Count -gt 0 }).File | Should -Be @($script:File)
        ($null -ne $script:Item.Envelope) | Should -Be $Content
        @($script:LogLines | Where-Object { $_ -like "*cannot be used*$($script:File)*" }).Count | Should -Be 1
    }

    It 'is blocked in the plan, and the plan of the others does not change' {
        $plan = Get-TestPlan $script:Source
        $planned = @($plan.items | Where-Object file -eq $script:File)
        $planned.Count | Should -Be 1
        $planned[0].action | Should -Be 'Blocked'
        $planned[0].reasons.Count | Should -BeGreaterThan 0
        Get-TestAction $plan $script:File | Should -Be (Get-TestAction $script:GoodPlan $script:File)
    }

    It 'is not compared, says so, and the others are' {
        foreach ($swap in $false, $true) {
            $sides = if ($swap) { @{ Reference = $script:GoodSource; Difference = $script:Source } } else { @{ Reference = $script:Source; Difference = $script:GoodSource } }
            $comparison = Compare-IbrBackupSource @sides -Catalog $script:Catalog
            $comparison.summary.NotCompared | Should -BeGreaterThan 0
            $comparison.summary.Changed | Should -Be 0
            $comparison.summary.Same | Should -Be ($script:GoodSource.Items.Count - 1)
            @($comparison.items | Where-Object status -eq 'NotCompared')[0].differences.Count | Should -BeGreaterThan 0
            # Without its identity the two sides cannot be joined: a note tells how to read the other side.
            $only = $comparison.summary.OnlyInReference + $comparison.summary.OnlyInDifference
            if ($script:Item.SourceId) { $only | Should -Be 0 } else { $only | Should -Be 1; ($comparison.notes -join ' ') | Should -BeLike '*could not be compared*' }
        }
    }

    It 'is listed with its problem in the viewer' {
        $viewer = ConvertTo-IbrViewerBackup -Source $script:Source -Catalog $script:Catalog
        $viewer.Rows.Count | Should -Be $script:GoodSource.Items.Count
        $row = @($viewer.Rows | Where-Object State -eq 'Problem')
        $row.Count | Should -Be 1
        $row[0].Problems | Should -Not -BeNullOrEmpty
        $viewer.Details[$row[0].Index].File | Should -Be $script:File
        @($viewer.Rows | Where-Object { -not $_.Readable }).Count | Should -Be $(if ($Content) { 0 } else { 1 })
    }
}

Describe 'An assignments file holding <Name>, with the right hash' -ForEach $assignmentCases {
    It 'blocks its object only, never restored without its assignments' {
        $backup = Copy-TestBackup
        Set-TestFile $backup ($script:File -replace '\.json$', '.assignments.json') $Text
        $source = Open-IbrBackupSource -Path $backup -Catalog $script:Catalog
        $bad = @($source.Items | Where-Object { $_.Problems.Count -gt 0 })
        $bad.File | Should -Be @($script:File)
        ($bad[0].Problems -join ' ') | Should -BeLike '*assignments file*'
        $plan = Get-TestPlan $source
        @($plan.items | Where-Object file -eq $script:File)[0].action | Should -Be 'Blocked'
        Get-TestAction $plan $script:File | Should -Be (Get-TestAction $script:GoodPlan $script:File)
        (ConvertTo-IbrViewerBackup -Source $source -Catalog $script:Catalog).Rows.Count | Should -Be $source.Items.Count
        (Compare-IbrBackupSource -Reference $source -Difference $script:GoodSource -Catalog $script:Catalog).summary.NotCompared | Should -Be 1
    }
}

Describe 'A common file that cannot be read, with the right hash' {
    It 'opens the backup and reports <File> holding <Text>' -ForEach @(
        @{ File = 'references.json'; Text = '{"Group":' }, @{ File = 'references.json'; Text = '[]' }, @{ File = 'references.json'; Text = 'null' }
        @{ File = 'secrets.json'; Text = '{"items":[{"value":"FakeSecret-NotReal"' }, @{ File = 'secrets.json'; Text = 'null' }, @{ File = 'secrets.json'; Text = '{}' }
        @{ File = 'secrets.json'; Text = '{"items":["x"]}' }, @{ File = 'secrets.json'; Text = '{"items":[{"typeKey":"PowerShellScript","sourceId":"x"}]}' }
        @{ File = 'secrets.json'; Text = '{"items":[{"typeKey":"PowerShellScript","sourceId":"x","secrets":["FakeSecret-NotReal"]}]}' }
    ) {
        $backup = Copy-TestBackup
        Set-TestFile $backup $File $Text
        $script:LogLines.Clear()
        $source = Open-IbrBackupSource -Path $backup -Catalog $script:Catalog
        $source.Items.Count | Should -Be $script:GoodSource.Items.Count
        $source.Integrity.Valid | Should -BeFalse
        ($source.Integrity.Errors -join ' ') | Should -BeLike "*$File*"
        ($script:LogLines -join ' ') | Should -Not -BeLike '*FakeSecret*'
        { Get-TestPlan $source } | Should -Not -Throw
    }
}

Describe 'Content the restore cannot use' {
    It 'blocks one Settings Catalog policy whose settings are <Text>' -ForEach @(@{ Text = '"text"' }, @{ Text = '[1]' }, @{ Text = '[{"settingInstance":"x"}]' }, @{ Text = 'null' }) {
        $item = @($script:GoodSource.Items | Where-Object TypeKey -eq 'SettingsCatalogPolicy')[0]
        $backup = Copy-TestBackup
        $envelope = Read-IbrJsonFile -Path (Join-Path $backup $item.File)
        $envelope.object.settings = ConvertFrom-Json -InputObject $Text -NoEnumerate
        Set-TestFile $backup $item.File (ConvertTo-IbrJson -InputObject $envelope)
        $source = Open-IbrBackupSource -Path $backup -Catalog $script:Catalog
        $plan = Get-TestPlan $source
        @($plan.items | Where-Object file -eq $item.File)[0].action | Should -Be 'Blocked'
        Get-TestAction $plan $item.File | Should -Be (Get-TestAction $script:GoodPlan $item.File)
        (ConvertTo-IbrViewerBackup -Source $source -Catalog $script:Catalog).Rows.Count | Should -Be $source.Items.Count
    }
}

Describe 'A collection the backup reads apart' {
    It 'must be there, unless the catalog says that it is optional' {
        $type = Copy-IbrJsonValue @($script:Catalog.types | Where-Object key -eq 'AppWithoutContent')[0]
        $envelope = [pscustomobject]@{
            ibr    = [pscustomobject]@{ typeKey = 'AppWithoutContent'; sourceId = 'x'; endpoint = [string]$type.endpoints[0].path }
            object = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.webApp'; id = 'x'; displayName = 'Contoso'; publisher = 'Contoso' }
        }
        (Test-IbrBackupItem -Envelope $envelope -Type $type) -join ' ' | Should -BeLike "*'relationships'*"
        $type.children[0] | Add-Member -NotePropertyName optional -NotePropertyValue $true -Force
        (Test-IbrBackupItem -Envelope $envelope -Type $type) -join ' ' | Should -Not -BeLike '*relationships*'
        $envelope.object | Add-Member -NotePropertyName relationships -NotePropertyValue 'text'
        (Test-IbrBackupItem -Envelope $envelope -Type $type) -join ' ' | Should -BeLike "*'relationships'*"
    }
}

Describe 'An encrypted archive with one object without typeKey' {
    BeforeAll {
        # A temporary folder of its own: other test files make folders of the same name in the shared one.
        $script:SavedTemp = @($env:TMP, $env:TEMP)
        $env:TMP = $env:TEMP = (New-Item -ItemType Directory -Path (Join-Path $TestDrive 'own-temp')).FullName
    }
    AfterAll { $env:TMP, $env:TEMP = $script:SavedTemp }

    It 'opens, blocks this object and leaves no clear text behind' {
        $backup = Copy-TestBackup
        $envelope = Read-IbrJsonFile -Path (Join-Path $backup $script:File)
        $envelope.ibr.PSObject.Properties.Remove('typeKey')
        Set-TestFile $backup $script:File (ConvertTo-IbrJson -InputObject $envelope)
        $password = [Security.SecureString]::new(); foreach ($character in 'Correct-Horse-Battery-42'.ToCharArray()) { $password.AppendChar($character) } # secret-scan:allow
        $protection = New-IbrPasswordProtection -Password $password -Iterations 100000
        [IO.Path]::GetTempPath().TrimEnd('\') | Should -Be $env:TEMP
        [void](Protect-IbrBackupFolder -Path $backup -Protection $protection -DestinationPath ($backup + '.ibrenc') -Confirm:$false)
        $source = Open-IbrBackupSource -Path ($backup + '.ibrenc') -Catalog $script:Catalog -Protection $protection
        @($source.Items | Where-Object { $_.Problems.Count -gt 0 }).File | Should -Be @($script:File)
        @(Get-ChildItem -LiteralPath $env:TEMP -Force).Count | Should -Be 0
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCcGiYUAY1kadJj
# HErUmUpDanG8oAWkoxgrVwNGWf8Y2aCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIGxlaF34CGftUuf5tm3dsCTjWHhCEctcSo17e2CfAD9RMA0GCSqG
# SIb3DQEBAQUABIIBgAic0yXu6qt80hr3M5c0hJOGSJ/m2K5Cy6D0hvEgtbkxm0or
# wqtAv9JOy5fMS9D9verRZ5JOolWiIl+4oYo8nPJ2samqSc3uCoJeML7U2VGVwS45
# 29rDo399y9/AoDcJgHvHol/VgVpu76Osv93Ir3D8MdrBlTSWca4vXsz3FC4QSg9Y
# 2J/5SQ96sZ/s+CzJmQ78U+8QMFu99ZXpTqLSu8RXJr5VxJBUztllKhJZSeB9sxBO
# x16kwwEUI7gh02D+WDBuPDIFGBcluZXylIEIuyuOteFyFeuimVqdlVVRTNbzk2xQ
# XnoNxNV33/pppUVLP2fJ45QvRaIAjw0vxnjRMkUFlLOGFOpfVV3GzONFk/euWmPJ
# NXkDkGxiZIXcMwqRlSrTVam4DBUNQy7LfskIKRDQfKd4bIVtyqY4GwrzCJpkasdR
# Z3zTBiXb8lsUplhCgCiLXLj09mkUARDbmG2Zd5Ds8gEpBP9vb/iewlHAZg4m3i21
# kCDK/Kjjn0IPQvbjKqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MzZaMC8GCSqGSIb3DQEJBDEiBCCbrBXQlhlmQwAtkfP0bqmh8ebOzvotkeB4MZ6x
# hAWhrTANBgkqhkiG9w0BAQEFAASCAgAycGmBoMTOOj4Gglxe26MIoHhkNXerCLDs
# hdmsqoOsg9ak8y/kJ8p5C9MhRiVQDLqrKqVGiiz3V7J+mmsn7mG0A9RPBN9Pwkzm
# FIVSZAgKAPeiJp2k5qu/52rQSOeyO5bw5BU5HJAC7u4cPWx/8HmtGNYj4odDr8aV
# 9LlVpeYQ6B6IO2DflsIaRrxc6WXWjNDeweIWrGYzl5guORXaBGcPz+ey7HeuxI3X
# W3gjCdRXZh1D2hAv13EtQNMt8n/tgn8WOV3H8x3txZRkK1Xrym72izjNSpvgPKj4
# gFj2hI98XYH3xWnnKH57uNAs9p0uJPcH09579izLAt6WbcRyXfvFLM5D9zoBPE/d
# PZ9oLLEPW96nI9cPITM9XY00gIB/sHTXICbGGVSc7BtnXs4RqTnBq3z6zFwcDVHX
# D9a0QO3CjaVMl1zhNY/FUUSLw3jMmDykWnvCRsSlnMH8nfZ0BjDFkNb9DzIWyhN6
# hX97XfBelmouhMsTAeDMLSyt+oqu6J8KBarCPGDqps3AEqS5GsyOv36RcdvYPmR0
# 0fl0p2Bl+Rg1SqwqPbXLUx/7LElNjJHSiuAamP2XfxdqLpZhe/WmDAEZtOzr0Rno
# yHEd23xQMLG59wBVewXEQeawIg8y9kXjK7jsQlU4DclccBMtY59sAcM0M7JjDYgL
# Gy+DY0XVSg==
# SIG # End signature block
