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
        [IO.File]::WriteAllText($copy, [IO.File]::ReadAllText((Join-Path $root 'Modules\SmartM365.IntuneAssessmentDesign.Core.psm1')) + "`r`n" + $Code)
        @(Find-ForbiddenCode $copy).Count | Should -BeGreaterThan 0
    }
    It 'the Graph module: the check finds <Case>' -ForEach @(
        @{ Case = 'another method'; From = '-Method GET'; To = '-Method POST' }, @{ Case = 'a method in a variable'; From = '-Method GET'; To = '-Method $m' }
        @{ Case = 'a body'; From = '-OutputType Json'; To = '-OutputType Json -Body $b' }, @{ Case = 'splatting'; From = '-OutputType Json'; To = '@more' }
        @{ Case = 'a second request'; From = 'Set-StrictMode -Version Latest'; To = 'Invoke-MgGraphRequest -Method GET -Uri $u' }, @{ Case = 'another server'; From = "'graph.microsoft.com'"; To = "'https://graph.microsoft.us'" }
    ) {
        $copy = Join-Path $TestDrive 'SmartM365.IntuneAssessmentDesign.Graph.psm1'
        $text = [IO.File]::ReadAllText((Join-Path $root 'Modules\SmartM365.IntuneAssessmentDesign.Graph.psm1'))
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
        $copy = Join-Path $TestDrive $File; $text = [IO.File]::ReadAllText((Get-ChildItem $root -Recurse -File -Filter $File | Select-Object -First 1).FullName); $text.Contains($From) | Should -BeTrue
        [IO.File]::WriteAllText($copy, $text.Replace($From, $To)); @(Find-ForbiddenCode $copy).Count | Should -BeGreaterThan 0
    }
    It 'refuses to write anywhere in the folder of the tool' { foreach ($folder in $root, (Join-Path $root 'Out'), (Join-Path $root 'Docs\Out'), (Join-Path $root 'Modules')) { { Assert-IadOutputFolder -Path $folder } | Should -Throw '*outside the folder of the tool*' } }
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
    It 'masks a token in the option <Option>, and keeps the rest of the command' -ForEach @(@{ Option = '-t' }, @{ Option = '/site' }, @{ Option = 'CID=' }, @{ Option = '--value=' }) {
        $json = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('{"url": "https://contoso.example", "site_key": "0123456789abcdef"}'))
        foreach ($token in $json, ('0123456789ABCDEF' * 2 + '-A1'), ('aB3' * 12)) {
            $line = 'agent_v26_1_2_177.exe ' + $Option + $(if ($Option.EndsWith('=')) { '' } else { ' ' }) + $token + ' -q'
            $masked = Protect-IadCommandLine $line
            $masked | Should -Not -Match ([regex]::Escape($token.Substring(0, 12))); $masked | Should -Match '^agent_v26_1_2_177\.exe .*\[masked\] -q$'
        }
        Protect-IadText ('Note ' + $json) | Should -Be '[masked]'
    }
    It 'keeps product codes, paths and names of files' -ForEach @(@{ Line = 'msiexec /x {00000000-0000-4000-8000-000000000001} /qn' }, @{ Line = 'powershell.exe -ExecutionPolicy Bypass -File .\Deploy\Install-W365-ApplicationForWorkplace01.ps1' }, @{ Line = '"C:\Program Files\Contoso\Application2026ForWorkplaceDevices.exe" /S' }) { Protect-IadCommandLine $Line | Should -BeExactly $Line }
    It 'masks every text of an assessment written by an earlier version' {
        $a = New-TestAssessment (Get-TestFullSource) $TestDrive
        $bad = "password: 'Fictitious-Old-1'" # secret-scan:allow
        $a.configuration[0].name = $bad; $a.configuration[0].description = $bad
        @($a.conflicts)[0].objects[0].value = $bad
        @($a.findings | Where-Object { @($_.evidence).Count -gt 0 })[0].evidence[0].current = $bad
        @($a.findings | Where-Object { @($_.gaps).Count -gt 0 })[0].gaps[0].current = $bad
        @($a.recommendations | Where-Object { @($_.changes).Count -gt 0 })[0].changes[0].current = $bad
        $a | Add-Member withheld @(Copy-IadJsonValue @($a.recommendations | Where-Object { @($_.changes).Count -gt 0 })[0]); $conflict = @($a.conflicts)[1]; $conflict.path = @('installCommandLine'); $conflict.objects[0].value = 'net user "Local Admin" Fictitious-Old-2' # secret-scan:allow
        $path = Save-IadAssessment $a (New-IadDecisionSet $a.assessmentId) (Join-Path $TestDrive 'old-texts')
        [IO.File]::ReadAllText((Join-Path $path 'assessment.json')) | Should -Match 'Fictitious-Old-1'
        $read = (Read-IadAssessment $path).Assessment
        ConvertTo-IadJson $read | Should -Not -Match 'Fictitious-Old'
        # An open question holds some recommendations back when the file is read.
        foreach ($item in $read.recommendations) { $item.recommendationId | Should -BeIn $a.recommendations.recommendationId; $item.evidenceHash | Should -BeIn $a.recommendations.evidenceHash }
        @($read.configuration.id) | Should -Be @($a.configuration.id)
    }
    It 'changes nothing in an assessment without a secret' {
        $a = New-TestAssessment (Get-TestSource) $TestDrive
        $path = Save-IadAssessment $a (New-IadDecisionSet $a.assessmentId) (Join-Path $TestDrive 'clean')
        $read = (Read-IadAssessment $path).Assessment
        foreach ($name in 'configuration', 'conflicts', 'problems') { ConvertTo-IadJson @($read.$name) | Should -BeExactly (ConvertTo-IadJson @($a.$name)) }
    }
    It 'masks a token in an assessment written by an earlier version' {
        $token = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('{"site_key": "0123456789abcdef01"}'))
        $assessment = New-TestAssessment (Get-TestSource) (Join-Path $TestDrive 'earlier'); $document = @($assessment.configuration | Where-Object { @($_.settings).Count -gt 0 })[0]; $row = @($document.settings)[0]
        $row.value = "agent.exe -t $token -q"; $row.key = 'property|x|installCommandLine'
        $path = Join-Path $TestDrive 'earlierassessment'; [void](Save-IadAssessment $assessment (New-IadDecisionSet $assessment.assessmentId) $path $null)
        @((Read-IadAssessment $path $null).Assessment.configuration | Where-Object id -EQ $document.id)[0].settings[0].value | Should -Be 'agent.exe -t [masked] -q'
    }
    It 'masks the secret whatever its form: <Line>' -ForEach @(
        @{ Line = 'powershell -c "Add-X -Password (ConvertTo-SecureString ''Summer-2026!'' -AsPlainText -Force)"' } # secret-scan:allow
        @{ Line = 'x.exe /pass:Summer2026' } # secret-scan:allow
        @{ Line = 'x.exe --pass Summer2026' } # secret-scan:allow
        @{ Line = 'x.exe /pw Summer2026' } # secret-scan:allow
        @{ Line = 'x.exe -pin Summer2026' } # secret-scan:allow
        @{ Line = 'msiexec /i a.msi ACTIVATIONCODE=Summer2026' } # secret-scan:allow
        @{ Line = 'x.exe /password:-Summer2026' } # secret-scan:allow
        @{ Line = 'x.exe TOKEN=/Summer2026' } # secret-scan:allow
        @{ Line = 'curl -u svc:Summer2026 https://h.example/a' } # secret-scan:allow
        @{ Line = 'curl -u "svc:my Summer2026" https://h.example/a' } # secret-scan:allow
        @{ Line = 'curl https://svc:Summer2026@h.example/a' } # secret-scan:allow
        @{ Line = 'net use Z: \\srv\share Summer2026 /user:svc' } # secret-scan:allow
        @{ Line = 'net use \\srv\share /user:svc Summer2026' } # secret-scan:allow
        @{ Line = 'net user svc Summer2026 /add' } # secret-scan:allow
        @{ Line = 'x.exe /password=\"my Summer2026\" /q' } # secret-scan:allow
        @{ Line = 'x.exe PWD="ab""cd Summer2026" /q' } # secret-scan:allow
        @{ Line = '7z x a.7z -pSummer2026 -y' } # secret-scan:allow
        @{ Line = 'x.exe DBPASS=Summer2026 /q' } # secret-scan:allow
        @{ Line = 'powershell "[pscredential]::new(''u'',''Summer2026'')"' } # secret-scan:allow
        @{ Line = 'x.exe -p Summer2026' } # secret-scan:allow
        @{ Line = 'x.exe --password=Summer2026,x' } # secret-scan:allow
        @{ Line = 'x.exe /password "Summer2026' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /v Password /t REG_SZ /d Summer2026 /f' } # secret-scan:allow
        @{ Line = 'reg.exe add "HKLM\Software\My App" /d "my Summer2026" /v AdminPassword /f' } # secret-scan:allow
        @{ Line = 'cmd /c "reg add HKLM\Software\Contoso /v ApiKey /d Summer2026 /f" && exit' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /v "Proxy Password" /d Summer2026' } # secret-scan:allow
        @{ Line = 'net user "Local Admin" Summer2026 /add' } # secret-scan:allow
        @{ Line = 'net user svc /add Summer2026' } # secret-scan:allow
        @{ Line = 'net use Z: "\\srv\my share" Summer2026 /user:svc' } # secret-scan:allow
        @{ Line = 'net use \\srv\share /user:"DOM\my svc" Summer2026' } # secret-scan:allow
        @{ Line = 'schtasks /create /tn a /ru svc /rp Summer2026' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /v "Proxy PasswordHash" /d Summer2026 /f' } # secret-scan:allow
        @{ Line = 'powershell Set-ItemProperty HKLM:\Software\Contoso -Name ''Proxy PasswordHash'' -Value Summer2026' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /v Password /d &Summer2026 /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /v Password /d ab&&Summer2026 /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /d ab&&Summer2026 /v Password /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /d &Summer2026 /v Password /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /v Password /d |Summer2026 /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /v Password /d ab||Summer2026 /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /d ab||Summer2026 /v Password /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /d |Summer2026 /v Password /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /v Ring /d 1 /f & reg add HKLM\Software\Contoso /v Password /d Summer2026 /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /d ab;Summer2026 /v Password /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /v Password /d ab;Summer2026 /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /d ab^&Summer2026 /v Password /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /v Password /d ab^|Summer2026 /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /v Password /d ab&Summer2026 /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /d Summer2026& /v Password /f' } # secret-scan:allow
        @{ Line = 'reg add HKLM\Software\Contoso /d Summer2026; /v Password /f' } # secret-scan:allow
        @{ Line = 'powershell Set-ItemProperty HKLM:\Software\Contoso -Value ab`;Summer2026 -Name Password' } # secret-scan:allow
        @{ Line = 'powershell Set-ItemProperty HKLM:\Software\Contoso -Name Password -Value ab` Summer2026' } # secret-scan:allow
        @{ Line = 'powershell Set-ItemProperty HKLM:\Software\Contoso -Name Password -Value "ab`" Summer2026"' } # secret-scan:allow
        @{ Line = 'powershell -c "Set-ItemProperty -Path HKLM:\Software\Contoso -Name ''Password'' -Value ''Summer2026''"' } # secret-scan:allow
        @{ Line = 'powershell New-ItemProperty HKLM:\Software\Contoso -Value Summer2026 -Name SiteToken' } # secret-scan:allow
    ) { $text = Protect-IadCommandLine $Line; $text | Should -Not -Match 'Summer'; $text | Should -Match '\[masked\]' }
    It 'keeps the usual command <Line>' -ForEach @(
        @{ Line = 'powershell.exe -ExecutionPolicy Bypass -File .\a.ps1' }
        @{ Line = 'powershell.exe -ExecutionPolicy Bypass .\a.ps1' }
        @{ Line = 'powershell.exe -ep bypass "C:\x\a b.ps1"' }
        @{ Line = 'msiexec /i "7z.msi" /qn /norestart' }
        @{ Line = 'msiexec /i a.msi REBOOT=ReallySuppress ALLUSERS=1 /l*v "C:\Windows\Temp\a.log"' }
        @{ Line = 'reg add HKLM\Software\Contoso /v Ring /d 1 /f' }
        @{ Line = 'setup.exe /S /D=C:\Contoso --url https://h.example:8443/a' }
        @{ Line = 'net use Z: /delete' }
        @{ Line = 'net user "Local Admin" /active:no' }
        @{ Line = 'net use Z: "\\srv\my share" /persistent:yes' }
        @{ Line = 'reg add HKLM\Software\Contoso /v DisablePasswordReveal /t REG_DWORD /d 1 /f' }
        @{ Line = 'reg add HKLM\Software\Contoso /v KeyboardLayout /d fr-FR /f && x.exe /d Contoso' }
        @{ Line = 'powershell Set-ItemProperty -Path HKLM:\Software\Contoso -Name Ring -Value Pilot' }
        @{ Line = 'reg add HKLM\Software\Contoso /v Ring /d Pilot /f & reg add HKLM\Software\Contoso /v Site /d Paris /f' }
        @{ Line = 'winget install --id Contoso.App -e' }
        @{ Line = 'setup.exe -u C:\a -mapping:x' }
        @{ Line = 'cmd /c "a.exe /quiet" && exit /b 3010' }
    ) { Protect-IadCommandLine $Line | Should -BeExactly $Line }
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
            # The ids of the Intune service plans are published by Microsoft and are the same in every tenant.
            $public = @(if ($file.Name -ceq 'SmartM365.IntuneAssessmentDesign.Licenses.json') { ($text | ConvertFrom-Json).plans.PSObject.Properties.Name })
            $public.Count | Should -BeIn 0, 13 -Because $file.Name
            foreach ($guid in [regex]::Matches($text, '\b[0-9a-fA-F]{8}-(?:[0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}\b')) { if ($guid.Value -cnotin $public) { $guid.Value | Should -Match '^00000000-0000-4000-8000-' -Because $file.Name } }
            $text | Should -Not -Match '\\\\[A-Za-z0-9-]+\\[a-z$-]+\$|\b(?!192\.0\.2\.)(?:10|172|192)\.\d{1,3}\.\d{1,3}\.\d{1,3}\b' -Because $file.Name
        }
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB+qluCxZs73Xw+
# 8fT4iA4jznoQlw+Hcg6KQm3ifey1aKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEILrSOlXKHrEeyHQ6kRM4VDt+YMGR8neuN1nNNp1Jv3tSMA0GCSqG
# SIb3DQEBAQUABIIBgCM5rjKR7evVfSYHXC5i5BYk2zyx6PHwGoyBxkhw3W9H9+53
# YeKyoFWqUugxJqBN8q0JVZ8Vy/4YuKwzy9Ydp5NdJqRmB/ndulWVi7LSmB9Jk0tZ
# Oeb6b5BRkN4znRxeEWp5JLvvXxZ0KfghYZo85BqedZEm+9bV7TvwWHvZeZky6dHZ
# guXO+uMk9BEKPaklVe1UOoaw9IIfIUZt0lacqA0JPx9iQGUvImGV1AO/U4lRW4wH
# q22bg45lsyaSRI6K5+UdXPwlME2+iMfxKKBEE2wNuqN6AnYrk2LFM94rIqEKIeWd
# HhFGDDmCwbmdlisv4RCTpWiSiWwoaIm3msXVBj7aSGp+hjjU5YYbV1EQs/aY6NwM
# FC2K3evp/jDJIpYB7I1KbkUrIzndfN9i/7b3/TxEdXqEm4QvrImBYQ++x2mIBJKo
# covX0Bd6ybS6dF+/d9SbG+izkE7VxjAFTbNyQ8jJwl4RkbXFxwpKs7ik9gUKsyCL
# xhD29YRnNGn1RCKpt6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcyMjE2
# MDlaMC8GCSqGSIb3DQEJBDEiBCDg8z20QlBlwjQ2SuzrOKNIJ6AOtpGvLojiGxy4
# ut4qkDANBgkqhkiG9w0BAQEFAASCAgBeAD19vbG6aa8l00/2GYMGSVgxiRprfGos
# azwCo12RJ48KS+qBRNnUfbB5G/YFNsaGLuExubxl3kX2Kc5iyPI43s5XEbPURzpR
# Gs247XXB8UdKnjmXLmp4H1oLDjXVcgkld9cx95HSe4vpDDsbhc4s+Ip45BYDFKkm
# w7/forVPpnIcaGAIuYBo+S71SCadWkuczVUhnoMDc2dSx1D1l/edXayK00n9Fl8q
# k/1rsH+xrLXi+LvT6XTPsmpAweSQ5OwXD7SgpCh44AhMsLAnF0F9nAJdRoIyswEq
# 5Vj62aeNegi2Y3giwwEhKNq0l4pIuNgVxsiiYPnpi+DofTBmO+YCvwNBBF4pQZLq
# tt/54dGhK2Ib4FUEEuoRqsYV0xI9doKJsWTsHa7N21lbCu6ssDMHEbuPVy4IFc7b
# 4+sDGj6SWlB9Dhq/PiToEJg+pFsQFSrW8KU3Ttv4ak6nwoXbkb4zS2yJE+Kl5H8G
# 18NF3Jgq1ikJb4oKMzsducQkSj95Kuq4Fh0751wqA5Eo8NAkWwy7r9hvGk+e+DUY
# eLtJ451qzcOA5JuqLeS+hLWGRAg1le69HgSOgvawwl6ge31VSiyXQH29E32qX87m
# JaVNRzbHhktFibj8J++zBFbY5kMxAqm/WUkjKddyYv/WDELSizZPu1hIR85VhamK
# NPLnO8dvGQ==
# SIG # End signature block
