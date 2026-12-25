#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the terms of use: text, recorded acceptance, window and command line.

.VERSION
    1.0.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    . (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Terms.ps1')
    $script:GuiText = [IO.File]::ReadAllText((Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery-GUI.ps1'))
}

Describe 'Terms of use: text' {
    It 'has the version of the program and says the essential' {
        $text = Get-IbrTermsText -AppRoot $script:AppRoot
        $text | Should -Match "(?m)^Version $([regex]::Escape((Get-IbrTermsVersion))) - "
        foreach ($part in 'GPL-3.0-only', 'without warranty of any kind', 'not a Microsoft product', 'recent backup of the target tenant', 'are not liable', 'permitted by applicable law', 'do not restrict any right') { $text | Should -Match ([regex]::Escape($part)) }
        $text | Should -Not -Match '\*\*|`|(?m)^#'
    }

    It 'stops clearly when the file is missing or of another version' {
        { Get-IbrTermsText -AppRoot $TestDrive } | Should -Throw '*TERMS-OF-USE.md*missing or damaged*'
        [IO.File]::WriteAllText((Join-Path $TestDrive 'TERMS-OF-USE.md'), "# Terms`n`nVersion 0.1 - 2020-01-01`n")
        { Get-IbrTermsText -AppRoot $TestDrive } | Should -Throw '*missing or damaged*'
    }
}

Describe 'Terms of use: recorded acceptance' {
    It 'is asked until it is accepted, and again for another version or a damaged file' {
        $path = Join-Path $TestDrive 'user\terms.json'
        Test-IbrTermsAccepted -Path $path | Should -BeFalse
        Save-IbrTermsAcceptance -Path $path
        Test-IbrTermsAccepted -Path $path | Should -BeTrue
        $saved = [IO.File]::ReadAllText($path) | ConvertFrom-Json -AsHashtable
        @($saved.Keys) | Should -Be @('version', 'acceptedUtc') -Because 'nothing about the user or the tenant is recorded'
        [IO.File]::WriteAllText($path, '{"version":"0.9"}')
        Test-IbrTermsAccepted -Path $path | Should -BeFalse
        [IO.File]::WriteAllText($path, 'not json')
        Test-IbrTermsAccepted -Path $path | Should -BeFalse
    }
}

Describe 'Terms of use: window' {
    It 'shows the text, never accepts with Enter alone, and only closes when it is read again' {
        $driver = Join-Path $TestDrive 'terms window.ps1'
        $result = Join-Path $TestDrive 'terms window.txt'
        [IO.File]::WriteAllText($driver, @'
param($App, $Result)
try {
    . (Join-Path $App 'SmartM365.IntuneBackupRecovery.Gui.Theme.ps1')
    $first = New-IbrGuiTermsWindow -Text 'Some terms'
    $again = New-IbrGuiTermsWindow -Text 'Some terms' -ReadOnly
    $text = 'text={0} default={1} cancel={2} again={3} close={4}' -f $first.FindName('TermsBox').Text, $first.FindName('AcceptButton').IsDefault, $first.FindName('DeclineButton').IsCancel, $again.FindName('AcceptButton').Visibility, $again.FindName('DeclineButton').Content
}
catch { $text = "$_" }
[IO.File]::WriteAllText($Result, $text)
'@)
        $process = Start-Process -FilePath (Get-Process -Id $PID).Path -WindowStyle Hidden -PassThru -ArgumentList ('-NoProfile -STA -ExecutionPolicy Bypass -File "{0}" -App "{1}" -Result "{2}"' -f $driver, $script:AppRoot, $result)
        $process.WaitForExit(60000) | Should -BeTrue
        Get-Content -LiteralPath $result -Raw | Should -Be 'text=Some terms default=False cancel=True again=Collapsed close=Close'
    }

    It 'loads WPF with the shared file: this window is the first one of the application' {
        $theme = Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Gui.Theme.ps1'
        $loaded = & (Get-Process -Id $PID).Path -NoProfile -NonInteractive -Command ". '$theme'; @([AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { `$_.GetName().Name -eq 'PresentationFramework' }).Count"
        $loaded | Should -Be 1
    }

    It 'opens only once accepted, then no longer asks; a refusal records nothing' {
        $start = $script:GuiText.IndexOf('function Confirm-IbrGuiTermsOfUse {')
        $function = $script:GuiText.Substring($start, $script:GuiText.IndexOf('function Show-IbrGuiTermsOfUse {') - $start)
        $driver = Join-Path $TestDrive 'terms start.ps1'
        $result = Join-Path $TestDrive 'terms start.txt'
        [IO.File]::WriteAllText($driver, @'
param($App, $Result)
try {
    . (Join-Path $App 'SmartM365.IntuneBackupRecovery.Gui.Theme.ps1')
    . (Join-Path $App 'SmartM365.IntuneBackupRecovery.Terms.ps1')
    $script:AppRoot = $App
    $script:Shown = 0
    function Get-IbrTermsAcceptancePath { return "$Result.json" }
    function Write-IbrLog { param($Message, $Level) [void]$Message; [void]$Level }
    ${function:New-TestTermsWindow} = ${function:New-IbrGuiTermsWindow}
    function New-IbrGuiTermsWindow {
        param($Text)
        $script:Shown++
        $window = New-TestTermsWindow -Text $Text
        $window.ShowActivated = $false; $window.WindowStartupLocation = 'Manual'; $window.Left = -20000
        $button = $window.FindName($script:Button)
        $window.Add_ContentRendered({ if ($button.Name -eq 'DeclineButton') { $window.Close() } else { $button.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) } }.GetNewClosure())
        return $window
    }
'@ + "`n" + $function + "`n" + @'
    $script:Button = 'DeclineButton'
    $refused = Confirm-IbrGuiTermsOfUse
    $saved = Test-Path -LiteralPath "$Result.json"
    $script:Button = 'AcceptButton'
    $accepted = Confirm-IbrGuiTermsOfUse
    $again = Confirm-IbrGuiTermsOfUse
    $text = "refused=$refused saved=$saved accepted=$accepted again=$again shown=$script:Shown"
}
catch { $text = "$_" }
[IO.File]::WriteAllText($Result, $text)
'@)
        $process = Start-Process -FilePath (Get-Process -Id $PID).Path -WindowStyle Hidden -PassThru -ArgumentList ('-NoProfile -STA -ExecutionPolicy Bypass -File "{0}" -App "{1}" -Result "{2}"' -f $driver, $script:AppRoot, $result)
        $process.WaitForExit(60000) | Should -BeTrue
        Get-Content -LiteralPath $result -Raw | Should -Be 'refused=False saved=False accepted=True again=True shown=2'
    }

    It 'is asked before the window, but not for the demonstration nor for a check' {
        $script:GuiText | Should -Match 'if \(-not \$Demo -and -not \$ValidateOnly -and -not \$SmokeTest -and -not \(Confirm-IbrGuiTermsOfUse\)\) \{ return 0 \}'
    }

    It 'has its own box for a restore, a resume and a rollback, never ticked beforehand' {
        foreach ($name in 'TermsCheck', 'ResumeTermsCheck', 'RollbackTermsCheck') {
            [regex]::Match($script:GuiText, "<CheckBox x:Name=`"$name`"[^>]*>").Value | Should -Match 'Content="I accept the terms of use"'
            $script:GuiText | Should -Match "Ui\.$name\.IsChecked = \`$false" -Because 'it is asked again each time'
        }
        $script:GuiText | Should -Not -Match 'if \([^)]*IbrTermsAccepted[^)]*\)[^\r\n]*TermsCheck'
    }
}

Describe 'Terms of use: home' {
    It 'opens the file of each document' {
        $code = [IO.File]::ReadAllText((Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery-Home.ps1'))
        $start = $code.IndexOf('function Get-IbrHomeDocument {')
        . ([scriptblock]::Create($code.Substring($start, $code.IndexOf('function Open-IbrHomeDocument {') - $start)))
        Split-Path -Path (Get-IbrHomeDocument -Name TermsOfUse) -Leaf | Should -Be 'TERMS-OF-USE.md'
        Split-Path -Path (Get-IbrHomeDocument -Name Documentation) -Leaf | Should -Be 'README.md'
        Split-Path -Path (Get-IbrHomeDocument -Name ReleaseNotes) -Leaf | Should -BeLike 'RELEASE-NOTES-*.md'
    }
}

# Confirmation of a restore. The resume and the rollback are in the RestoreSafety and RollbackSafety tests.
Describe 'Terms of use: restore from the window' {
    BeforeAll {
        $ast = [Management.Automation.Language.Parser]::ParseInput($script:GuiText, [ref]$null, [ref]$null)
        . ([scriptblock]::Create(@($ast.FindAll({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -in 'Confirm-IbrGuiRestore', 'Test-IbrGuiTermsCheck' }, $false) | ForEach-Object { $_.Extent.Text }) -join "`n"))
        function Show-IbrGuiMessage { param($Text, $Icon, $Buttons) [void]$Icon; $script:Messages += $Text; if ($Buttons) { 'Yes' } }
        function Write-IbrLog { param($Message) [void]$Message }
    }

    It 'refuses without the acceptance, whatever the other confirmations, and still needs them with it' {
        $id = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
        $script:Messages = @()
        $script:State = @{ Connection = [pscustomobject]@{ TenantId = $id }; Profile = [pscustomobject]@{ Environment = 'Production' }; Plan = [pscustomobject]@{ targetTenantId = $id; summary = [pscustomobject]@{ Create = 1; Update = 0; Assign = 0; Skip = 0; Blocked = 0 } } }
        $script:Ui = @{ ConfirmTenantBox = [pscustomobject]@{ Text = $id }; ProductionConfirmCheck = [pscustomobject]@{ IsChecked = $true }; TermsCheck = [pscustomobject]@{ IsChecked = $false } }
        Confirm-IbrGuiRestore | Should -BeFalse
        $script:Messages.Count | Should -Be 1
        $script:Messages[0] | Should -BeLike '*accept the terms of use*'
        $script:Ui.TermsCheck.IsChecked = $true
        Confirm-IbrGuiRestore | Should -BeTrue
        $script:Ui.ProductionConfirmCheck.IsChecked = $false
        Confirm-IbrGuiRestore | Should -BeFalse
        $script:Ui.ProductionConfirmCheck.IsChecked = $true; $script:Ui.ConfirmTenantBox.Text = ''
        Confirm-IbrGuiRestore | Should -BeFalse
    }
}
