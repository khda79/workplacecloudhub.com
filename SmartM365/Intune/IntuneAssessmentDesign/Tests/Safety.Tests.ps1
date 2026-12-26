#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    $root = Split-Path $PSScriptRoot -Parent
    # The tests hold the forbidden words themselves.
    $scripts = @(Get-ChildItem $root -Recurse -File | Where-Object { $_.Extension -in '.ps1', '.psm1', '.psd1' -and $_.DirectoryName -ne $PSScriptRoot } | ForEach-Object FullName)
}

Describe 'Read only' {
    It 'no script has network code, write code or a link to another tool' { $scripts.Count | Should -BeGreaterThan 14; @(Find-ForbiddenCode $scripts) | Should -BeNullOrEmpty }
    It 'the check finds <Case>' -ForEach @(
        @{ Case = 'a POST'; Code = 'Invoke-RestMethod -Method POST -Uri $u' }, @{ Case = 'a Graph command'; Code = 'Invoke-MgGraphRequest -Method PATCH -Uri $u' }, @{ Case = 'a web client'; Code = '[Net.Http.HttpClient]::new()' }
        @{ Case = 'a COM web client'; Code = 'New-Object -ComObject MSXML2.XMLHTTP' }, @{ Case = 'a restore function'; Code = 'function Restore-IadItem { }' }, @{ Case = 'a write function'; Code = 'Update-IbrTargetItem -Id 1' }
        @{ Case = 'a Graph address'; Code = '$u = "https://graph.microsoft.com/beta"' }, @{ Case = 'a link to the other tool'; Code = 'Import-Module ..\IntuneBackupRecovery\x.psm1' }
    ) {
        $copy = Join-Path $TestDrive 'copy.psm1'
        [IO.File]::WriteAllText($copy, [IO.File]::ReadAllText((Join-Path $root 'SmartM365.IntuneAssessmentDesign.Core.psm1')) + "`r`n" + $Code)
        @(Find-ForbiddenCode $copy).Count | Should -BeGreaterThan 0
    }
    It 'the catalog holds read permissions only' { foreach ($p in (Get-IadCatalog).types.readPermission) { $p | Should -Match '\.Read\.All$' }; [IO.File]::ReadAllText((Join-Path $root 'Catalog\SmartM365.IntuneAssessmentDesign.Catalog.json')) | Should -Not -Match 'ReadWrite|PATCH|POST|DELETE' }
}

Describe 'Secrets' {
    It 'no secret and no script content in the collection, the assessment or the documents' {
        $path = Join-Path $TestDrive 'c'; [void](New-IadCollection -Source (Get-TestSource) -Path $path)
        $assessment = New-IadAssessment (Read-IadCollection $path) (Get-IadRuleSet); $set = New-IadDecisionSet $assessment.assessmentId
        $texts = @(Get-ChildItem $path -Recurse -File | ForEach-Object { [IO.File]::ReadAllText($_.FullName) }) + (ConvertTo-IadJson $assessment) + (ConvertTo-IadJson (New-IadDesignDocument $assessment $set Target fr -Draft)) + (ConvertTo-IadJson @(New-IadChangeWorkbook $assessment $set fr | Select-Object Name, Rows))
        foreach ($text in $texts) { $text | Should -Not -Match 'Fictitious-(Only|Secret)|scriptContent|Romance' }
    }
    It 'finds <Form>' -ForEach @(
        @{ Form = 'NamedSecret'; Text = '$clientSecret = "abcdef123"' }, @{ Form = 'PlainSecureText'; Text = "ConvertTo-SecureString 'abc' -AsPlainText -Force" }, @{ Form = 'PrivateKey'; Text = '-----BEGIN RSA PRIVATE KEY-----' } # secret-scan:allow
        @{ Form = 'ConnectionString'; Text = 'Server=a;Password=abcd1234;Database=b' }, @{ Form = 'SharedSignature'; Text = 'https://x/y?sv=1&sig=abcdefghijklmnopqrstu%3D' }, @{ Form = 'BearerToken'; Text = 'Authorization: Bearer abcdefghijklmnopqrstuvwxyz' }, @{ Form = 'CommandPassword'; Text = "tool.exe --password 'abcd1234'" } # secret-scan:allow
    ) { $found = Get-IadSecretIndicator -Text "line 1`r`n$Text"; $found.form | Should -Contain $Form; $found[0].line | Should -Be 2; ($found | ConvertTo-Json) | Should -Not -Match 'abc' }
    It 'does not flag <_>' -ForEach '$password = Read-Host -AsSecureString', '$password = $env:APP_PASSWORD', '$password = ""', 'Write-Output "Enter the password"' { (Get-IadSecretIndicator -Text $_).Count | Should -Be 0 }
    It 'masks a secret in a description' { $s = Get-TestSource; (Get-TestType $s 'CompliancePolicy').objects[0].description = "password: 'Fictitious-In-Text'"; ConvertTo-IadJson (New-TestAssessment $s $TestDrive) | Should -Not -Match 'Fictitious-In-Text' }
}

Describe 'Source files' {
    It 'scripts are ASCII and hold no internal value' {
        foreach ($file in @(Get-ChildItem $root -Recurse -File)) {
            $text = [IO.File]::ReadAllText($file.FullName)
            if ($file.Extension -in '.ps1', '.psm1') { $text | Should -Not -Match '[^\x00-\x7F]' -Because $file.Name }
            foreach ($guid in [regex]::Matches($text, '\b[0-9a-fA-F]{8}-(?:[0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}\b')) { $guid.Value | Should -Match '^00000000-0000-4000-8000-' -Because $file.Name }
            $text | Should -Not -Match '\\\\[A-Za-z0-9-]+\\[a-z$-]+\$|\b(?:10|172|192)\.\d{1,3}\.\d{1,3}\.\d{1,3}\b' -Because $file.Name
        }
    }
}
