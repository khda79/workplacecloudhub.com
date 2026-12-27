#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the terms of use: text, recorded acceptance, window and command line.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    . (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Terms.ps1')
    $script:GuiText = [IO.File]::ReadAllText((Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1'))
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
    . (Join-Path $App 'UI\SmartM365.IntuneBackupRecovery.Gui.Theme.ps1')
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

    It 'starts a backup without encryption only once the box is ticked; Enter and Escape cancel' {
        $driver = Join-Path $TestDrive 'risk window.ps1'
        $result = Join-Path $TestDrive 'risk window.txt'
        [IO.File]::WriteAllText($driver, @'
param($App, $Result)
try {
    . (Join-Path $App 'UI\SmartM365.IntuneBackupRecovery.Gui.Theme.ps1')
    $click = { param($Control) $Control.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }
    $lines = foreach ($case in 'untouched', 'ticked', 'unticked', 'canceled') {
        $window = New-IbrGuiUnencryptedWindow -Tenant 'lab' -Environment 'Production' -Folder 'C:\Backups' -Risk 'First risk', 'Second risk'
        $window.ShowActivated = $false; $window.WindowStartupLocation = 'Manual'; $window.Left = -20000
        $accept = $window.FindName('AcceptButton'); $check = $window.FindName('RiskCheck'); $cancel = $window.FindName('DeclineButton')
        $window.Add_ContentRendered({
                if ($case -ne 'untouched') { $check.IsChecked = $true; & $click $check }
                if ($case -eq 'unticked') { $check.IsChecked = $false; & $click $check }
                $script:Enabled = $accept.IsEnabled
                if ($case -ne 'canceled') { & $click $accept }
                if ($window.IsVisible) { $window.Close() }
            }.GetNewClosure())
        '{0}={1}' -f $case, [bool]$window.ShowDialog()
    }
    $text = '{0} default={1} escape={2} risks={3} folder={4}' -f ($lines -join ' '), $cancel.IsDefault, $cancel.IsCancel, $window.FindName('RiskText').Text.Contains('Second risk'), $window.FindName('TenantText').Text.Contains('C:\Backups')
}
catch { $text = "$_" }
[IO.File]::WriteAllText($Result, $text)
'@)
        $process = Start-Process -FilePath (Get-Process -Id $PID).Path -WindowStyle Hidden -PassThru -ArgumentList ('-NoProfile -STA -ExecutionPolicy Bypass -File "{0}" -App "{1}" -Result "{2}"' -f $driver, $script:AppRoot, $result)
        $process.WaitForExit(60000) | Should -BeTrue
        Get-Content -LiteralPath $result -Raw | Should -Be 'untouched=False ticked=True unticked=False canceled=False default=True escape=True risks=True folder=True'
    }

    It 'asks about the risks in the window before the backup starts' {
        $start = $script:GuiText.IndexOf('function Invoke-IbrGuiBackup {')
        $function = $script:GuiText.Substring($start, $script:GuiText.IndexOf('#region Backups tab') - $start)
        $ask = $function.IndexOf('if (-not (Confirm-IbrGuiUnencryptedBackup -Folder $root)) { return }')
        $ask | Should -BeGreaterThan 0
        $ask | Should -BeLessThan $function.IndexOf('Start-IbrGuiJob')
    }

    It 'loads WPF with the shared file: this window is the first one of the application' {
        $theme = Join-Path $script:AppRoot 'UI\SmartM365.IntuneBackupRecovery.Gui.Theme.ps1'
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
    . (Join-Path $App 'UI\SmartM365.IntuneBackupRecovery.Gui.Theme.ps1')
    . (Join-Path $App 'Modules\SmartM365.IntuneBackupRecovery.Terms.ps1')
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
        $code = [IO.File]::ReadAllText((Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-Home.ps1'))
        $start = $code.IndexOf('function Get-IbrHomeDocument {')
        . ([scriptblock]::Create($code.Substring($start, $code.IndexOf('function Open-IbrHomeDocument {') - $start)))
        Split-Path -Path (Get-IbrHomeDocument -Name TermsOfUse) -Leaf | Should -Be 'TERMS-OF-USE.md'
        Split-Path -Path (Get-IbrHomeDocument -Name Documentation) -Leaf | Should -Be 'README.md'
        Split-Path -Path (Get-IbrHomeDocument -Name ReleaseNotes) -Leaf | Should -BeLike 'RELEASE-NOTES-*.md'
        $saved = $script:AppRoot
        try {
            $script:AppRoot = Join-Path $TestDrive 'app [1]'
            [void][IO.Directory]::CreateDirectory((Join-Path $script:AppRoot 'Docs'))
            foreach ($version in '1.9.0', '1.10.0') { [IO.File]::WriteAllText((Join-Path $script:AppRoot "Docs\RELEASE-NOTES-$version.md"), 'x') }
            Split-Path -Path (Get-IbrHomeDocument -Name ReleaseNotes) -Leaf | Should -Be 'RELEASE-NOTES-1.10.0.md' -Because 'brackets in the folder name are not a pattern'
        }
        finally { $script:AppRoot = $saved }
    }
}

# Confirmation of a restore. The resume and the rollback are in the RestoreSafety and RollbackSafety tests.
Describe 'Terms of use: restore from the window' {
    BeforeAll {
        $ast = [Management.Automation.Language.Parser]::ParseInput($script:GuiText, [ref]$null, [ref]$null)
        . ([scriptblock]::Create(@($ast.FindAll({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -in 'Confirm-IbrGuiRestore', 'Get-IbrGuiPlanPackageText', 'Test-IbrGuiTermsCheck' }, $false) | ForEach-Object { $_.Extent.Text }) -join "`n"))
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAxbA89ehPmGo1e
# 9F0eiPC8guCCipQarBndAn8uG+ZCK6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEII7uez2TgDI7s1HIsESugzBUH+MWEbaZFiBjYB0j/uP9MA0GCSqG
# SIb3DQEBAQUABIIBgIban72J7X7NhNsSkfEeuFzL8XEE22QOX4uwnO/Nio/Hjq7B
# 5izRNwYAp9f5etzQIY4BUsts02XpLDZNfJ146ay2emeWhZ0PaS2ph7NhWESpv4e/
# zUKWxetahrPum6HD5XZ6jPCpBsG7+Pj3CD/oaCoaXJwupWUpFbKAdHiNgm7NGC0s
# Pn8+fQs7RNBLXtdypSXIR7xyV5R8aEVYQ+hwIy4QiLeiA+81FM4EZ7XNaBG0ReRm
# Dm2Y+fzzH3NLjY+nFrBzXNMdsYB4mA5PnVHDRjHXILsfvjo3pg7RIeZzh1n4hqp8
# P5nRQvr6PaeBYeeh4glOAxG2119+zLkXk0FCot6qL8bbRmzF0KYga1+rRPOvSyUL
# e2BIqY0x0bzPTB1HkElGk7S5DoxRrL23rcVIXAS8IyhkTTVHH/at5L/NP60MWiUh
# rIiI6fo4+hPXKynSVNamzBPe/FSwFGe3mJedzp2ZLBee61BD4GFmej1TqQ/x2Dmr
# cN2/R2sSKvb0Cqq0daGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNjAw
# MzlaMC8GCSqGSIb3DQEJBDEiBCBAcr6IMCGuBwll1ocOI0DA0yIu+W4xUVPX22VH
# hlDZJTANBgkqhkiG9w0BAQEFAASCAgAbTIN/ZgXU5RgtI2y/GBYSoyY0CeEQV0pq
# AFDKF2S1Rj1gWnytjFde9wb9ZG1qQnj+gCIKkWuOcSk19C8G/bHRLFTdAtx6Bdg3
# uFjrJJsyocpMbbCVahK5cViGqSAsk4aU7Yeli85hNSqPm7u4Vkm0t0B9NdPvZqy4
# PdKT5hKjFPggCq1COgix97wzXQoLgyXOE/omKgfuIZX56GEZwVvqxRNoFr2GPbs1
# JA7YReC+rjC79XcMpHyJFzoN/Tm9Puak0Z2+ZiTl3gBAzQRE0N4pTb/KUs2Kwmy8
# jfpxBU928qJSiDG1chntk96Di0mgi1N66Abpoz5jIJhXCiCgS0pSp0bI75KKH9wx
# pVs8RQiohF+aq1kB6D3YHNKTYXV50JwGqQj7zUnbPie42jH7Uq3npOFf1sWPPn+6
# cg2dm6iPlFEkhwxA0/329VwSdvzhdtX7IbdQrKhbEL11CRUg+V2e4iwRMhdhT3MM
# ML3MKsFfqyctCzWJPNQRc9SJCDtcvXhChXOPwYIrgbqzxJSJd8Ta7IGjFM8o7Ynt
# 5O88D5XV0VDRpzOBoilYWnSWGrt/MjQoQ1SEHQrciDuvrgM84Yhvxd4uCwtjoerr
# TpULsYHypYk3oSJDkoB+H60++N+auLNTVIgpQQ/u9JKT4MIw/RO7pkobDiaudMqS
# yMaklk13Bg==
# SIG # End signature block
