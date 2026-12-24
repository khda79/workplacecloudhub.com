#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the start of the backup and restore window and for its shared files.

.VERSION
    0.4.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    $script:Pwsh = (Get-Process -Id $PID).Path
    $script:GuiText = [IO.File]::ReadAllText((Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery-GUI.ps1'))
}

Describe 'Backup and restore window: start' {
    It 'stops with a clear message when <_> is missing' -ForEach @('SmartM365.IntuneBackupRecovery.Gui.Theme.ps1', 'SmartM365.IntuneBackupRecovery.Gui.Masking.ps1') {
        $copy = Join-Path $TestDrive ('app-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        [void][IO.Directory]::CreateDirectory($copy)
        Get-ChildItem -LiteralPath $script:AppRoot -File | Where-Object { $_.Extension -in '.ps1', '.psm1', '.template' } | Copy-Item -Destination $copy
        foreach ($folder in 'Adapters', 'Catalog') { Copy-Item -LiteralPath (Join-Path $script:AppRoot $folder) -Destination $copy -Recurse }
        Remove-Item -LiteralPath (Join-Path $copy $_)
        $output = & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $copy 'SmartM365-IntuneBackupRecovery-GUI.ps1') -ValidateOnly 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 1
        ($output -replace '\s+', ' ') | Should -Match 'missing or damaged'
    }

    It 'leaves no demonstration folder after -ValidateOnly -Demo' {
        $temp = Join-Path $TestDrive 'temp'
        [void][IO.Directory]::CreateDirectory($temp)
        $saved = $env:TEMP, $env:TMP
        try {
            $env:TEMP = $temp; $env:TMP = $temp
            & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery-GUI.ps1') -ConfigPath (Join-Path $TestDrive 'config.json') -Demo -ValidateOnly 2>&1 | Out-Null
            $LASTEXITCODE | Should -Be 0
        }
        finally { $env:TEMP = $saved[0]; $env:TMP = $saved[1] }
        @(Get-ChildItem -LiteralPath $temp -Filter 'SmartM365-IBR-*').Count | Should -Be 0
    }
}

Describe 'Backup and restore window: display' {
    It 'shows the object detail through the masking only' {
        $start = $script:GuiText.IndexOf('function Show-IbrGuiExplorerDetail {')
        $detail = $script:GuiText.Substring($start, $script:GuiText.IndexOf('function Invoke-IbrGuiVerifyBackup {') - $start)
        $detail | Should -Match 'Get-IbrGuiDisplayObject'
        $detail | Should -Not -Match '\$envelope\.object'
    }

    It 'hides scripts and custom values again when another object is selected' {
        $script:GuiText | Should -Match 'ShowContentCheck\.IsChecked = \$false; Show-IbrGuiExplorerDetail'
    }

    It 'uses the shared theme and no color of its own for the controls' {
        [regex]::Matches($script:GuiText, '<!--IBR-THEME-->').Count | Should -Be 1
        $script:GuiText | Should -Not -Match '<Style TargetType="(Button|TextBox|ComboBox|CheckBox|TabItem)"'
    }
}
