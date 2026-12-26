#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    $root = Split-Path $PSScriptRoot -Parent
    # The tests hold the forbidden words themselves.
    $scripts = @(Get-ChildItem $root -Recurse -File | Where-Object { $_.Extension -in '.ps1', '.psm1', '.psd1' -and $_.DirectoryName -ne $PSScriptRoot -and $_.Name -ne 'SmartM365-IntuneAssessmentDesign-CheckSources.ps1' } | ForEach-Object FullName)
}

Describe 'Read only' {
    It 'only the Graph module reads the network, with one GET; no write code, no link to another tool' { $scripts.Count | Should -BeGreaterThan 14; @(Find-ForbiddenCode $scripts) | Should -BeNullOrEmpty }
    It 'the script that checks the Microsoft pages is for development: one GET, public pages only, never called by the tool' {
        $file = Join-Path $root 'Tools\SmartM365-IntuneAssessmentDesign-CheckSources.ps1'
        @(Find-ForbiddenCode $file | Where-Object { $_ -notmatch ': Invoke-WebRequest$' }) | Should -BeNullOrEmpty
        $text = [IO.File]::ReadAllText($file)
        [regex]::Matches($text, 'Invoke-WebRequest').Count | Should -Be 1; $text | Should -MatchExactly 'Invoke-WebRequest -Method GET -Uri'; $text | Should -Match "StartsWith\('https://learn\.microsoft\.com/'\)"
        foreach ($script in $scripts) { [IO.File]::ReadAllText($script) | Should -Not -Match 'CheckSources' }
    }
    It 'the check finds <Case>' -ForEach @(
        @{ Case = 'a POST'; Code = 'Invoke-RestMethod -Method POST -Uri $u' }, @{ Case = 'a Graph command'; Code = 'Invoke-MgGraphRequest -Method PATCH -Uri $u' }, @{ Case = 'a web client'; Code = '[Net.Http.HttpClient]::new()' }
        @{ Case = 'a COM web client'; Code = 'New-Object -ComObject MSXML2.XMLHTTP' }, @{ Case = 'a restore function'; Code = 'function Restore-IadItem { }' }, @{ Case = 'a write function'; Code = 'Update-IbrTargetItem -Id 1' }
        @{ Case = 'a command name in a variable'; Code = '$c = "Invoke-RestMethod"; & $c -Uri $u' }
        @{ Case = 'a Graph address'; Code = '$u = "https://graph.microsoft.com/beta"' }, @{ Case = 'a link to the other tool'; Code = 'Import-Module ..\IntuneBackupRecovery\x.psm1' }
    ) {
        $copy = Join-Path $TestDrive 'copy.psm1'
        [IO.File]::WriteAllText($copy, [IO.File]::ReadAllText((Join-Path $root 'SmartM365.IntuneAssessmentDesign.Core.psm1')) + "`r`n" + $Code)
        @(Find-ForbiddenCode $copy).Count | Should -BeGreaterThan 0
    }
    It 'the Graph module: the check finds <Case>' -ForEach @(
        @{ Case = 'another method'; From = '-Method GET'; To = '-Method POST' }, @{ Case = 'a method in a variable'; From = '-Method GET'; To = '-Method $m' }
        @{ Case = 'a body'; From = '-OutputType Json'; To = '-OutputType Json -Body $b' }, @{ Case = 'splatting'; From = '-OutputType Json'; To = '@more' }
        @{ Case = 'a second request'; From = 'Set-StrictMode -Version Latest'; To = 'Invoke-MgGraphRequest -Method GET -Uri $u' }, @{ Case = 'another server'; From = "'graph.microsoft.com'"; To = "'https://graph.microsoft.us'" }
    ) {
        $copy = Join-Path $TestDrive 'SmartM365.IntuneAssessmentDesign.Graph.psm1'
        $text = [IO.File]::ReadAllText((Join-Path $root 'SmartM365.IntuneAssessmentDesign.Graph.psm1'))
        $text.Contains($From) | Should -BeTrue
        [IO.File]::WriteAllText($copy, $text.Replace($From, $To))
        @(Find-ForbiddenCode $copy).Count | Should -BeGreaterThan 0
    }
    It 'the window: the check finds <Case>' -ForEach @(
        @{ Case = 'another program'; File = 'SmartM365-IntuneAssessmentDesign-GUI.ps1'; From = 'Start-Process -FilePath $Url'; To = 'Start-Process -FilePath $Url -Verb RunAs' }
        @{ Case = 'any address'; File = 'SmartM365-IntuneAssessmentDesign-GUI.ps1'; From = "'https://learn.microsoft.com/', [StringComparison]::Ordinal)) { throw"; To = "'https://', [StringComparison]::Ordinal)) { throw" }
        @{ Case = 'a second start'; File = 'SmartM365-IntuneAssessmentDesign-GUI.ps1'; From = 'Invoke-Item -LiteralPath $Path'; To = 'Start-Process -FilePath $Url' }
        @{ Case = 'another library'; File = 'SmartM365.IntuneAssessmentDesign.Gui.Theme.ps1'; From = 'PresentationCore, WindowsBase'; To = 'PresentationCore, System.Net.Http' }
        @{ Case = 'another Windows function'; File = 'SmartM365.IntuneAssessmentDesign.Gui.SignIn.ps1'; From = 'static extern IntPtr GetConsoleWindow();'; To = 'static extern IntPtr GetConsoleWindow(); [DllImport("wininet.dll")] static extern int InternetOpenA();' }
        @{ Case = 'a changed start picture'; File = 'SmartM365.GuiSplash.ps1'; From = 'PresentationCore'; To = 'PresentationCore ' }
    ) {
        $copy = Join-Path $TestDrive $File; $text = [IO.File]::ReadAllText((Join-Path $root $File)); $text.Contains($From) | Should -BeTrue
        [IO.File]::WriteAllText($copy, $text.Replace($From, $To)); @(Find-ForbiddenCode $copy).Count | Should -BeGreaterThan 0
    }
    It 'the catalog holds read permissions only' { foreach ($p in (Get-IadCatalog).types.readPermissions) { $p | Should -Match '\.Read\.All$' }; [IO.File]::ReadAllText((Join-Path $root 'Catalog\SmartM365.IntuneAssessmentDesign.Catalog.json')) | Should -Not -MatchExactly 'ReadWrite|PATCH|POST|DELETE' }
}

Describe 'Secrets' {
    It 'no secret and no script content in the collection, the assessment or the documents' {
        $path = Join-Path $TestDrive 'c'; [void](New-IadCollection -Source (Get-TestFullSource) -Path $path)
        $assessment = New-IadAssessment (Read-IadCollection $path) (Get-IadRuleSet); $set = New-IadDecisionSet $assessment.assessmentId
        $texts = @(Get-ChildItem $path -Recurse -File | ForEach-Object { [IO.File]::ReadAllText($_.FullName) }) + (ConvertTo-IadJson $assessment) + (ConvertTo-IadJson (New-IadDesignDocument $assessment $set Target fr -Draft)) + (ConvertTo-IadJson @(New-IadChangeWorkbook $assessment $set fr | Select-Object Name, Rows))
        foreach ($text in $texts) { $text | Should -Not -Match 'Fictitious-(Only|Secret)|"\w*[sS]criptContent":|Romance|largeIcon|themeColorLogo' }
    }
    It 'removes a secret from any text of an object, before it is written' {
        $s = Get-TestSource; $o = (Get-TestType $s 'EndpointSecurityPolicy').objects[0]
        $o.description = "password: 'Fictitious-Deep-1'" # secret-scan:allow
        $o | Add-Member extra ([pscustomobject]@{ list = @('ok', 'Password=Fictitious-Deep-2;'); inner = [pscustomobject]@{ value = 'https://x/y?sig=abcdefghijklmnopFictitious-Deep-3' } }) # secret-scan:allow
        $path = Join-Path $TestDrive 'deep'; [void](New-IadCollection -Source $s -Path $path)
        foreach ($f in Get-ChildItem $path -Recurse -File) { [IO.File]::ReadAllText($f.FullName) | Should -Not -Match 'Fictitious-Deep' }
        (Read-IadCollection $path).Incomplete | Should -BeFalse
    }
    It 'masks <Name>, whatever its shape' -ForEach @(@{ Name = 'wifiPassword' }, @{ Name = 'adminAccountPassword' }, @{ Name = 'preSharedKey' }, @{ Name = 'productKey' }, @{ Name = 'kioskModeExitCode' }, @{ Name = 'license' }, @{ Name = 'qrCodeImage' }) {
        foreach ($value in 'Fictitious-Deep-1', [pscustomobject]@{ type = 'image/png'; value = 'Fictitious-Deep-1' }, @('Fictitious-Deep-1')) { $o = [pscustomobject]@{ list = @([pscustomobject]@{ $Name = $value }) }; Remove-IadSecretValue $o; $o.list[0].$Name | Should -Be '[masked]' }
    }
    It 'keeps flags, numbers and names close to a secret' { $o = [pscustomobject]@{ passwordRequired = $true; isKioskModeExitCodeSet = $true; passwordMinimumLength = 6; passwordRequiredType = 'numeric'; licenseType = 'productKey' }; $before = $o | ConvertTo-Json; Remove-IadSecretValue $o; $o | ConvertTo-Json | Should -Be $before }
    It 'masks the secret of the command <Line>' -ForEach @(@{ Line = 'setup.exe /S /password abcd1234' }, @{ Line = 'setup.exe LICENSEKEY=abcd1234 /qn' }, @{ Line = 'x.exe -p "abcd1234 b" -y' }, @{ Line = 'msiexec /i a.msi TOKEN="abcd1234" /qn' }, @{ Line = 'a.exe --api-key:abcd1234' }) { $text = Protect-IadCommandLine $Line; $text | Should -Not -Match 'abcd'; $text | Should -Match '\[masked\]' }
    It 'keeps a command without secret' { Protect-IadCommandLine 'msiexec /i "7z.msi" /qn /norestart' | Should -Be 'msiexec /i "7z.msi" /qn /norestart' }
    It 'keeps only the size and hash of configuration files' {
        $s = Get-TestFullSource; $o = (Get-TestType $s 'DeviceConfiguration').objects[0]; foreach ($n in 'configurationXml', 'customXml', 'eapXml') { $o | Add-Member $n ([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('<a>Fictitious-Deep-1</a>'))) }
        $c = New-TestCollection $s $TestDrive; $read = $c.Objects | Where-Object Id -EQ $o.id; @($read.Contents.path) | Should -Be 'configurationXml', 'customXml', 'eapXml'; $read.Object.PSObject.Properties.Name | Should -Not -Contain 'customXml'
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
        foreach ($file in @(Get-ChildItem $root -Recurse -File | Where-Object Name -NotLike '*.config.json')) {
            $text = [IO.File]::ReadAllText($file.FullName)
            if ($file.Extension -in '.ps1', '.psm1') { $text | Should -Not -Match '[^\x00-\x7F]' -Because $file.Name }
            foreach ($guid in [regex]::Matches($text, '\b[0-9a-fA-F]{8}-(?:[0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}\b')) { $guid.Value | Should -Match '^00000000-0000-4000-8000-' -Because $file.Name }
            $text | Should -Not -Match '\\\\[A-Za-z0-9-]+\\[a-z$-]+\$|\b(?!192\.0\.2\.)(?:10|172|192)\.\d{1,3}\.\d{1,3}\.\d{1,3}\b' -Because $file.Name
        }
    }
}
