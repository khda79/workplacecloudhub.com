#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the home window and the launchers: both tools open in their own process, the
    home window has no engine, no sign-in and no writing.

.VERSION
    0.4.0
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

    It 'opens both tools, each in its own window, and reports a missing one' {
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
        [IO.File]::WriteAllText($tool, 'param([string]$ConfigPath, [switch]$Demo) Start-Sleep -Seconds 8; [IO.File]::WriteAllText((Join-Path $PSScriptRoot "marker.json"), (@{ ConfigPath = $ConfigPath; Demo = [bool]$Demo; Apartment = [string][Threading.Thread]::CurrentThread.GetApartmentState() } | ConvertTo-Json))')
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
