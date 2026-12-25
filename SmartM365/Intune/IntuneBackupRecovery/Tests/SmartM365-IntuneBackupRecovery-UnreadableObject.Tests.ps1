#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of a backup that holds one object the tool cannot read, although its hash is
    right: the object is reported and blocked, every other object stays usable when the backup is
    opened, planned, compared and shown in the viewer. The Graph transport is simulated.

.VERSION
    1.0.0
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
    foreach ($file in 'SmartM365.IntuneBackupRecovery.Gui.Masking.ps1', 'SmartM365.IntuneBackupRecovery.Viewer.Menu.ps1', 'SmartM365.IntuneBackupRecovery.Viewer.Data.ps1', 'SmartM365.IntuneBackupRecovery.Viewer.Detail.ps1', 'Tests\SmartM365-IntuneBackupRecovery-TestHelpers.ps1') { . (Join-Path $script:AppRoot $file) }
    $script:Catalog = Initialize-IbrViewerEngine -AppRoot $script:AppRoot
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Compare.psm1') -Force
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
