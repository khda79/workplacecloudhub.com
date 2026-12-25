#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the home window and the launchers: both tools open in their own process, the
    home window has no engine, no sign-in and no writing.

.VERSION
    1.0.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    $script:Pwsh = (Get-Process -Id $PID).Path
    $script:HomeScript = Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery-Home.ps1'
    $script:HomeText = [IO.File]::ReadAllText($script:HomeScript)
    # A space in the folder: the path must reach the tools in one piece.
    $script:Work = Join-Path $TestDrive 'home work'
    [void][IO.Directory]::CreateDirectory($script:Work)
    $script:Config = Join-Path $script:Work 'my config.json'
    $config = Get-Content -LiteralPath (Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.config.json.template') -Raw | ConvertFrom-Json
    $config.Paths.LogDirectory = Join-Path $script:Work 'logs'
    $config.Paths.BackupRoot = Join-Path $script:Work 'backups'
    $config.Paths.RunRoot = Join-Path $script:Work 'runs'
    [IO.File]::WriteAllText($script:Config, ($config | ConvertTo-Json -Depth 20))
    function Wait-TestFile([string]$Path, [string]$Pattern, [int]$Seconds = 40) {
        $end = [datetime]::UtcNow.AddSeconds($Seconds)
        while ([datetime]::UtcNow -lt $end) {
            if ((Test-Path -LiteralPath $Path) -and (Get-Content -LiteralPath $Path -Raw -ErrorAction SilentlyContinue) -match $Pattern) { return $true }
            Start-Sleep -Milliseconds 200
        }
        return $false
    }
}

Describe 'Home window: limits' {
    It 'loads the shared theme and the start screen only' {
        $script:HomeText | Should -Not -Match 'Import-Module|\.psm1|Microsoft\.Graph\.Auth'
        @([regex]::Matches($script:HomeText, "SmartM365\.[A-Za-z.]+\.ps1") | ForEach-Object Value | Sort-Object -Unique) | Should -Be @('SmartM365.GuiSplash.ps1', 'SmartM365.IntuneBackupRecovery.Gui.Theme.ps1')
    }

    It 'has no backup, restore, sign-in or stop command' {
        $ast = [Management.Automation.Language.Parser]::ParseFile($script:HomeScript, [ref]$null, [ref]$null)
        $commands = @($ast.FindAll({ param($node) $node -is [Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { [string]$_.GetCommandName() } | Sort-Object -Unique)
        $commands | Where-Object { $_ -match '^(Connect-|Invoke-(Ibr(Graph|Backup|Restore|Rollback)|Mg|Rest|Web|Expression)|Stop-Process|Set-Content|Add-Content|Out-File|Remove-Item|New-Item)' } | Should -BeNullOrEmpty
        $script:HomeText | Should -Not -Match '\.Kill\('
    }

    It 'is the only window with the start screen of six seconds' {
        $script:HomeText | Should -Match 'MinimumDurationMs 6000'
        foreach ($name in 'GUI', 'Viewer') { [IO.File]::ReadAllText((Join-Path $script:AppRoot "SmartM365-IntuneBackupRecovery-$name.ps1")) | Should -Not -Match 'GuiSplash' }
    }
}

Describe 'Home window: start' {
    It 'stops with a clear message when the shared theme is missing' {
        $copy = Join-Path $script:Work 'copy'
        [void][IO.Directory]::CreateDirectory($copy)
        Copy-Item -LiteralPath $script:HomeScript -Destination $copy
        $output = & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $copy (Split-Path $script:HomeScript -Leaf)) -ValidateOnly 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 1
        ($output -replace '\s+', ' ') | Should -Match 'missing or damaged'
    }

    It 'builds its window with -ValidateOnly' {
        & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $script:HomeScript -ValidateOnly 2>&1 | Out-Null
        $LASTEXITCODE | Should -Be 0
    }

    It 'opens the three tools, each in its own window, and reports a missing one' {
        $before = (Get-FileHash -LiteralPath $script:Config).Hash
        $output = & $script:Pwsh -NoProfile -STA -ExecutionPolicy Bypass -File $script:HomeScript -SmokeTest -ConfigPath $script:Config 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 0 -Because $output
        # The logs of the tools prove that they received the configuration.
        foreach ($name in 'GUI', 'Viewer') { @(Get-ChildItem -LiteralPath (Join-Path $script:Work 'logs') -Filter "*-$name*.log").Count | Should -BeGreaterThan 0 }
        (Get-FileHash -LiteralPath $script:Config).Hash | Should -Be $before
    }
}

Describe 'Home window: opened tools' {
    BeforeAll {
        # A harmless script takes the place of the tool. The home process ends before it.
        $script:Marker = Join-Path $script:Work 'marker.json'
        $tool = Join-Path $script:Work 'fake tool.ps1'
        [IO.File]::WriteAllText($tool, 'param([string]$ConfigPath, [switch]$Demo) $native = Add-Type -Namespace IbrTest -Name Native -PassThru -MemberDefinition "[DllImport(`"kernel32.dll`")] public static extern IntPtr GetConsoleWindow(); [DllImport(`"user32.dll`")] public static extern bool IsWindowVisible(IntPtr window);"; $console = $native::GetConsoleWindow(); Start-Sleep -Seconds 8; [IO.File]::WriteAllText((Join-Path $PSScriptRoot "marker.json"), (@{ ConfigPath = $ConfigPath; Demo = [bool]$Demo; Apartment = [string][Threading.Thread]::CurrentThread.GetApartmentState(); Console = $console -ne [IntPtr]::Zero; ConsoleVisible = $native::IsWindowVisible($console) } | ConvertTo-Json))')
        $failing = Join-Path $script:Work 'failing tool.ps1'
        [IO.File]::WriteAllText($failing, 'param([string]$ConfigPath, [switch]$Demo) exit 3')
        $driver = Join-Path $script:Work 'driver.ps1'
        [IO.File]::WriteAllText($driver, @'
param($AppFolder, $Tool, $Failing, $Config, $Result)
$ConfigPath = ''; $Demo = [switch]$true; $ValidateOnly = [switch]$false; $SmokeTest = [switch]$false; $CaptureFolder = ''; $CaptureWidth = 0; $CaptureHeight = 0; $CaptureScale = 100
$text = [IO.File]::ReadAllText((Join-Path $AppFolder 'SmartM365-IntuneBackupRecovery-Home.ps1'))
$text = $text.Substring(0, $text.IndexOf('try { Start-IbrHome }')).Replace('$script:AppRoot = $PSScriptRoot', '$script:AppRoot = $AppFolder')
. ([scriptblock]::Create($text.Substring($text.IndexOf('Set-StrictMode'))))
$watch = [Diagnostics.Stopwatch]::StartNew()
$window = Show-IbrHomeSplash -Build { Initialize-IbrHomeWindow }
$seen = @{ SplashSeconds = $watch.Elapsed.TotalSeconds; WindowBuilt = $window -is [Windows.Window] }
$script:State.ConfigPath = $Config
$script:Tools.Restore.File = $Tool
$script:Tools.Viewer.File = $Failing
Open-IbrHomeTool -Key Restore
Open-IbrHomeTool -Key Restore
Open-IbrHomeTool -Key Viewer
$seen.Count = $script:State.Opened.Count
[void]$script:State.Opened[1].Process.WaitForExit(30000)
Update-IbrHomeTool
$seen.FailedText = $script:Ui.ViewerStatus.Text
$seen.RunningText = $script:Ui.RestoreStatus.Text
$seen.ToolStillRunning = -not $script:State.Opened[0].Process.HasExited
[IO.File]::WriteAllText($Result, ($seen | ConvertTo-Json))
'@)
        $result = Join-Path $script:Work 'seen.json'
        $script:DriverOutput = & $script:Pwsh -NoProfile -STA -ExecutionPolicy Bypass -File $driver $script:AppRoot $tool $failing $script:Config $result *>&1 | Out-String
        $script:Seen = if (Test-Path -LiteralPath $result) { Get-Content -LiteralPath $result -Raw | ConvertFrom-Json -AsHashtable } else { throw $script:DriverOutput }
    }

    It 'keeps the start screen for six seconds while the window is built' {
        $script:Seen.SplashSeconds | Should -BeGreaterOrEqual 5.9
        $script:Seen.SplashSeconds | Should -BeLessThan 15
        $script:Seen.WindowBuilt | Should -BeTrue
    }

    It 'opens the comparison in the viewer, on its own page' {
        $script:HomeText.Contains('if ($Key -eq ''Compare'') { $list.Add(''-Compare'') }') | Should -BeTrue
        $script:HomeText | Should -Match 'x:Name="CompareButton"'
    }

    It 'does not open the same tool twice' { $script:Seen.Count | Should -Be 2 }

    It 'says when a tool did not open' {
        $script:Seen.FailedText | Should -Match 'Did not open \(exit code 3\)'
        $script:Seen.RunningText | Should -Be 'Opening the demonstration...'
    }

    It 'leaves an opened tool running when it is closed, and passes -Demo and -ConfigPath' {
        $script:Seen.ToolStillRunning | Should -BeTrue
        Wait-TestFile $script:Marker '\}' | Should -BeTrue
        $marker = Get-Content -LiteralPath $script:Marker -Raw | ConvertFrom-Json
        $marker.ConfigPath | Should -Be $script:Config
        $marker.Demo | Should -BeTrue
        $marker.Apartment | Should -Be 'STA'
        # The Windows sign-in needs the console window of the tool; the user must not see it.
        $marker.Console | Should -BeTrue
        $marker.ConsoleVisible | Should -BeFalse
    }
}

Describe 'Launchers' {
    It '<File> starts <Script>' -ForEach @(
        @{ File = 'Start-SmartM365-IntuneBackupRecovery.cmd'; Script = 'SmartM365-IntuneBackupRecovery-Home.ps1' }
        @{ File = 'Start-SmartM365-IntuneBackupRecovery-Viewer.cmd'; Script = 'SmartM365-IntuneBackupRecovery-Viewer.ps1' }
        @{ File = 'Start-SmartM365-IntuneBackupRecovery-GUI.cmd'; Script = 'SmartM365-IntuneBackupRecovery-GUI.ps1' }
        @{ File = 'Start-SmartM365-IntuneBackupRecovery-Demo.cmd'; Script = 'SmartM365-IntuneBackupRecovery-GUI.ps1' }
    ) {
        $text = [IO.File]::ReadAllText((Join-Path $script:AppRoot $File))
        $text | Should -Match ([regex]::Escape("%~dp0$Script"))
        $text | Should -Match '-STA'
        Test-Path -LiteralPath (Join-Path $script:AppRoot $Script) | Should -BeTrue
    }

    It 'the viewer launcher starts the viewer with its arguments' {
        $config = Join-Path $script:Work 'launcher.json'
        $logs = Join-Path $script:Work 'launcher-logs'
        [IO.File]::WriteAllText($config, (@{ Paths = @{ LogDirectory = $logs } } | ConvertTo-Json))
        & (Join-Path $script:AppRoot 'Start-SmartM365-IntuneBackupRecovery-Viewer.cmd') -ValidateOnly -ConfigPath $config
        $LASTEXITCODE | Should -Be 0
        Wait-TestFile (Join-Path $logs 'SmartM365-IntuneBackupRecovery-Viewer.log') 'Viewer validation completed' | Should -BeTrue
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDQDd6moEAMW9Wi
# nlrIvbLNiSQHHVYamM/nnlCMD5PB7KCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIK5qFcJAxKk6SM330lZmS9NlrZ3ziub3+zfaCTU/7pmeMA0GCSqG
# SIb3DQEBAQUABIIBgCcpw+LNZKIguVn5HOMABwQjnkplkdXp+J7PrlgMEIy8OYwZ
# k5q2qQUx0nJj/zIHAjwJVJBvNLEw9MkHU7wxXkqnt5NuyXjvIjeRFCZ90l+R/4ui
# YAD6zDLDaSb8B/Qe1LRci4WUEy1aDJzU2XmJPKjUVFIrldYfPAq8LDm5zhWi1vs4
# NMt7jew+mLgylARz167TRfpFz8HJ7gOCg/t3U0O/nblp/zGw3yjk/1dfIw1U1j4I
# +YYQxainggdp+RabMnNYoRXFI22hSZkx5T017ED1cMApHx471aZlsSFSfi345GQX
# PY+XwvTZwanDDVAX+00Vz0R5sRDQDZukeBxtbDc87hWhxaU/ValVuitDRK1NLcNS
# qN1Z6gDTLFRFM5dZPdVJv3teKXbQGWuFLY/baPsxqIBDOgLNPw+mj1y1ZllQ+KNN
# UHVH0SuvjiVZ63aBo6j8p04ihTA56NxjQqXduo0qGAibp/Pm/SfO4PXjYvZAKBxD
# tUopA/5aCweexPzcjqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjUxMTEx
# MTBaMC8GCSqGSIb3DQEJBDEiBCAX076yAG4I4Y6RLrwL6MtrCao7PvqQ8JgAiPF0
# LIjNEjANBgkqhkiG9w0BAQEFAASCAgCSTozemdUekW8sZlM9LWMRR2T07DCKI+ao
# Ha2/JS+JtgVuAytviuwEBevHK0GpQxXhWVAg/mTE2KVvL3sYxHURRVIiBQrtwSHD
# 7mY2nkfagX235xeOXN7nyC4zTYzL44f9i7wzn8kcgytd1OChbYfl7VSBLeWw87CH
# XykLbmnXj6oCfFLdfll9LqwXX4NYxeWsU3NrAsyskRq8zpBOhIzKZ9Yu1HQibno+
# UH9AKjqDcNrkjdqWj4P0Sc0I+TUTuXhHWUThJaVBkpNwexJ8fNvNDs/SiUJP8iiH
# bGdbl20SFqmiWzwSpbh9ATGXNYKTf1KVtGMo5NqidCJx20EID7LD0zn1itN9gC8z
# etG6nYtSQVODPqo7AqIkAnenkxayhMcJkkrUWr5LT8pkE3XDs1i2bs8xyEHn1La+
# CBIhnoODDMkEymNHDowBvwYU/glnVsw71Y5Qo6M9xJNTNLUNDen5lFDNJXoUvnw7
# iDPiW5LK4vBc3U2AMfDz0H/UX+nXz0uXAYp4Lmk8OwjA18bhNZ5C1sHxYf3puHqG
# PbuvSGa+SXallGFFWbaLXW8cEnAc3Xm1t46pNnxZQD7GhoomNfkWaDNH9I/18O9Y
# f1VGtiqbOHqwXWS+g125bp4kWkHcmx9ptsiqAC9VD4uRAwDSMh9NmjvGU10Ns02k
# +o3DWHMPew==
# SIG # End signature block
