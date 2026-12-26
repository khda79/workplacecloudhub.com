#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '..\SmartM365.IntuneAssessmentDesign.IbrSource.psm1') -Force
    $protection = New-IadPasswordProtection -Password (ConvertTo-SecureString 'Fictitious-Password-1' -AsPlainText -Force) -Iterations 100000 # secret-scan:allow
    # The first 41 types are the ones of a backup 1.0.0.
    $backupTypes = @((Get-IadCatalog).types | Where-Object id -LE 41)
    function New-Backup {
        # Fictitious backup, in the format of the other tool, made from the fictitious tenant.
        param([int]$Schema = 3, [string[]]$Without = @(), [scriptblock]$Change)
        $source = Get-TestFullSource; $root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N')); [void][IO.Directory]::CreateDirectory($root)
        $results = foreach ($type in $backupTypes) {
            if ($type.key -in $Without) { continue }
            $objects = @((Get-TestType $source $type.key).objects); $n = 0
            foreach ($object in $objects) {
                $n++; $base = "$($type.key)/item$n"; $list = ''
                if ($object.PSObject.Properties['assignments']) { $list = "item$n.assignments.json"; Save-IadJsonFile (Join-Path $root "$base.assignments.json") ([ordered]@{ typeKey = $type.key; sourceId = $object.id; assignments = @($object.assignments) }); $object.PSObject.Properties.Remove('assignments') }
                Save-IadJsonFile (Join-Path $root "$base.json") ([ordered]@{ ibr = [ordered]@{ typeKey = $type.key; sourceId = $object.id; odataType = (Get-IadPropertyText $object '@odata.type'); endpoint = $type.endpoints[0].path; assignmentsFile = $list; sideFiles = @() }; object = $object })
            }
            [ordered]@{ key = $type.key; status = 'Exported'; count = $objects.Count; excluded = 0; failed = 0; errors = @() }
        }
        $names = [ordered]@{}; foreach ($group in $source.groups) { $names[$group.id] = [ordered]@{ resolved = $true; displayName = $group.displayName; groupTypes = @(); membershipRule = (Get-IadPropertyText $group 'membershipRule') } }
        $names['00000000-0000-4000-8000-00000000dead'] = [ordered]@{ resolved = $false; displayName = ''; reason = 'x' }
        Save-IadJsonFile (Join-Path $root 'references.json') ([ordered]@{ Group = $names })
        Set-Content (Join-Path $root 'secrets.json') 'NEVER-READ-THIS'
        $files = foreach ($file in Get-ChildItem $root -Recurse -File) { [ordered]@{ path = [IO.Path]::GetRelativePath($root, $file.FullName).Replace('\', '/'); sha256 = (Get-FileHash $file.FullName).Hash; size = $file.Length } }
        $manifest = [pscustomobject]@{ backupSchemaVersion = $Schema; toolName = 'x'; toolVersion = '1.0.0'; createdUtc = '2026-12-20T08:00:00Z'; tenantId = '00000000-0000-4000-8000-000000000001'; tenantDisplayName = 'Contoso'; status = 'Complete'; types = @($results); unclassified = @(); files = @($files) }
        if ($Change) { & $Change $manifest $root }
        Save-IadJsonFile (Join-Path $root 'manifest.json') $manifest
        return $root
    }
    function Get-ImportedCollection { param([string]$Path) $result = Import-IadBackup -Path $Path -Protection $protection -DataRoot (Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))); return (Read-IadCollection -Path $result.Path -Protection $protection) }
    function Get-ExitCode { param([scriptblock]$Code) try { [void](& $Code) } catch { return $_.Exception.Data['IadExitCode'] } return 0 }
}

Describe 'Import of a backup' {
    It 'gives the same results as the collection of the same tenant' {
        $collection = Get-ImportedCollection (New-Backup); $rules = Get-IadRuleSet
        $collection.Problems.Count | Should -Be 0; $collection.Manifest.createdAt | Should -Be '2026-12-20T08:00:00Z'
        @($collection.Types.Values | Where-Object State -EQ 'NotInSource').Count | Should -Be 18; $collection.Types['VppToken'].State | Should -Be 'NotInSource'
        $source = Get-TestFullSource; $source.PSObject.Properties.Remove('managedPlatforms')
        foreach ($type in $source.types) { if ($type.key -notin $backupTypes.key) { $type.state = 'NotInSource'; $type.objects = @() } }
        $expected = New-TestAssessment $source $TestDrive; $actual = New-IadAssessment $collection $rules
        foreach ($finding in $expected.findings) { (Get-TestResult $actual $finding.ruleId).result | Should -Be $finding.result -Because $finding.ruleId }
        $actual.recommendations.recommendationId | Should -Be $expected.recommendations.recommendationId
        @($collection.Groups.Values | Where-Object displayName -EQ '').Count | Should -Be 0; $collection.Groups.Count | Should -Be @($source.groups).Count
        (Get-TestResult $actual 'IAD-CON-001').result | Should -Be 'NotEvaluated'
        ConvertTo-IadJson (New-IadDesignDocument $actual (New-IadDecisionSet $actual.assessmentId) AsIs en) | Should -Match 'from a backup of Smart Intune Backup'
    }
    It 'never opens the file of secrets, and changes nothing in the backup' {
        $path = New-Backup; $before = Get-ChildItem $path -Recurse -File | Get-FileHash | ForEach-Object Hash
        $lock = [IO.File]::Open((Join-Path $path 'secrets.json'), 'Open', 'Read', 'None')
        try { (Get-ImportedCollection $path).Problems.Count | Should -Be 0 } finally { $lock.Dispose() }
        Get-ChildItem $path -Recurse -File | Get-FileHash | ForEach-Object Hash | Should -Be $before
    }
    It 'reads format <_>' -ForEach 1, 2, 3 { (Get-ImportedCollection (New-Backup -Schema $_ -Without 'TenantSetting', 'ReusableSetting')).Types['TenantSetting'].State | Should -Be 'NotInSource' }
    It 'refuses <Case> with exit code 4' -ForEach @(
        @{ Case = 'a newer format'; Change = { param($m) $m.backupSchemaVersion = 4 } }, @{ Case = 'another manifest'; Change = { param($m) $m.PSObject.Properties.Remove('backupSchemaVersion') } }, @{ Case = 'a manifest without types'; Change = { param($m) $m.PSObject.Properties.Remove('types') } }
    ) { $path = New-Backup -Change $Change; Get-ExitCode { Read-IadBackupSource $path } | Should -Be 4 }
    It 'refuses an interrupted backup' { $path = New-Backup; Rename-Item $path 'x.partial'; Get-ExitCode { Read-IadBackupSource (Join-Path $TestDrive 'x.partial') } | Should -Be 4 }
    It 'reports <Case>, never as compliant' -ForEach @(
        @{ Case = 'a changed object'; Change = { param($m, $r) [void]$m; Add-Content (Join-Path $r 'EndpointSecurityPolicy\item1.json') ' ' } }
        @{ Case = 'a missing object'; Change = { param($m, $r) [void]$m; Remove-Item (Join-Path $r 'EndpointSecurityPolicy\item1.json') } }
        @{ Case = 'changed assignments'; Change = { param($m, $r) [void]$m; Add-Content (Join-Path $r 'EndpointSecurityPolicy\item1.assignments.json') ' ' } }
        @{ Case = 'an object out of the list'; Change = { param($m) $m.files = @($m.files | Where-Object path -NE 'EndpointSecurityPolicy/item1.json') } }
        @{ Case = 'a type read in part'; Change = { param($m) ($m.types | Where-Object key -EQ 'EndpointSecurityPolicy').status = 'Partial' } }
    ) {
        $collection = Get-ImportedCollection (New-Backup -Change $Change); $collection.Types['EndpointSecurityPolicy'].State | Should -Be 'Failed'; $collection.Incomplete | Should -BeTrue
        (Get-TestResult (New-IadAssessment $collection (Get-IadRuleSet)) 'IAD-SEC-004').result | Should -Not -Be 'Compliant'
    }
    It 'opens an encrypted backup in memory' {
        $path = New-Backup; $file = Join-Path $TestDrive 'backup.ibrenc'
        [void](Protect-IadCollectionFolder -Path $path -Protection $protection -DestinationPath $file); $bytes = [IO.File]::ReadAllBytes($file); $bytes[1] = [byte][char]'B'; $bytes[2] = [byte][char]'R'; [IO.File]::WriteAllBytes($file, $bytes)
        Test-IadBackupPath $file | Should -BeTrue; (Read-IadBackupHeader $file).protection.kind | Should -Be 'Password'
        (Get-ImportedCollection $file).Problems.Count | Should -Be 0; Get-ExitCode { Read-IadCollection -Path $file -Protection $protection } | Should -Be 4
        Get-ExitCode { Read-IadBackupSource $file (New-IadPasswordProtection -Password (ConvertTo-SecureString 'Fictitious-Password-2' -AsPlainText -Force) -Iterations 100000) } | Should -Be 4 # secret-scan:allow
    }
    It 'must be encrypted when the tenant is unknown' { $path = New-Backup; Get-ExitCode { Import-IadBackup -Path $path -Protection $null -DataRoot $TestDrive } | Should -Be 5; Test-IadBackupPath $path | Should -BeTrue; Test-IadBackupPath (New-Item (Join-Path $TestDrive 'empty') -ItemType Directory -Force).FullName | Should -BeFalse }
}

Describe 'The import is optional' {
    It 'no other file needs it' {
        $root = Split-Path $PSScriptRoot -Parent
        foreach ($file in Get-ChildItem $root -Filter '*.psm1') { if ($file.Name -notlike '*IbrSource*') { Get-Content $file.FullName -Raw | Should -Not -Match 'IbrSource' -Because $file.Name } }
        $copy = Join-Path $TestDrive 'app'; Copy-Item $root $copy -Recurse; Remove-Item (Join-Path $copy '*IbrSource.psm1'); Remove-Item (Join-Path $copy '*.config.json')
        $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -NonInteractive -File (Join-Path $copy 'SmartM365-IntuneAssessmentDesign.ps1') -Action ValidateRules 2>&1 | Out-String; $LASTEXITCODE | Should -Be 0; $text | Should -Match 'Rules valid'
        $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -NonInteractive -File (Join-Path $copy 'SmartM365-IntuneAssessmentDesign.ps1') -Action Import -BackupPath x -OutputPath (Join-Path $TestDrive 'o') 2>&1 | Out-String; $LASTEXITCODE | Should -Be 1; $text | Should -Match 'optional'
        $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -NonInteractive -STA -File (Join-Path $copy 'SmartM365-IntuneAssessmentDesign-GUI.ps1') -ValidateOnly 2>&1 | Out-String; $LASTEXITCODE | Should -Be 0 -Because $text
    }
}
