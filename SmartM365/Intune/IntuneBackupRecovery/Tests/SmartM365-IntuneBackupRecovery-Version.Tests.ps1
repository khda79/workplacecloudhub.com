#Requires -Version 7.5
<#
.SYNOPSIS
    Offline tests of the version: the engine, the windows and the documents name the same one, and
    the support levels written in the documents are those of the catalog.

.VERSION
    0.4.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

BeforeAll {
    Set-StrictMode -Version Latest
    $script:AppRoot = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    $script:Version = (Get-IbrToolInfo).ToolVersion
    $script:Read = { param([string]$Name) Get-Content -LiteralPath (Join-Path $script:AppRoot $Name) -Raw }
}

Describe 'Version' {
    It 'is written in the header of <_>' -ForEach @('SmartM365-IntuneBackupRecovery.ps1', 'SmartM365-IntuneBackupRecovery-GUI.ps1', 'SmartM365-IntuneBackupRecovery-Viewer.ps1', 'SmartM365-IntuneBackupRecovery-Home.ps1') {
        [regex]::Match((& $script:Read $_), '(?m)^\.VERSION\s+(\S+)').Groups[1].Value | Should -Be $script:Version
    }

    It 'is the one the home window shows' {
        & $script:Read 'SmartM365-IntuneBackupRecovery-Home.ps1' | Should -Match ([regex]::Escape("`$script:VersionText = '$($script:Version) Preview'"))
    }

    It 'is the one of the documents, with its own release notes' {
        & $script:Read 'README.md' | Should -Match ([regex]::Escape("Preview ($($script:Version))"))
        & $script:Read 'ARCHITECTURE.md' | Should -Match ([regex]::Escape("Version: $($script:Version) (preview)"))
        & $script:Read 'COVERAGE-MATRIX.md' | Should -Match ([regex]::Escape("Tool version: $($script:Version) (preview"))
        & $script:Read "RELEASE-NOTES-$($script:Version).md" | Should -Match ([regex]::Escape("# Smart Intune Backup & Recovery $($script:Version) (preview)"))
    }

    It 'gives the support levels of the catalog in the current release notes' {
        $types = @((& $script:Read 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json' | ConvertFrom-Json).types)
        $count = { param([string]$Level) @($types | Where-Object supportValidated -EQ $Level).Count }
        $expected = '{0} types `Full`, {1} types `Partial`, {2} types `None`' -f (& $count 'Full'), (& $count 'Partial'), (& $count 'None')
        foreach ($name in "RELEASE-NOTES-$($script:Version).md", 'COVERAGE-MATRIX.md') { & $script:Read $name | Should -Match ([regex]::Escape($expected)) -Because $name }
    }

    It 'has no broken link to a file or a section in <_>' -ForEach @('README.md', 'ARCHITECTURE.md', 'COVERAGE-MATRIX.md', 'RELEASE-NOTES-0.4.0.md') {
        foreach ($link in [regex]::Matches((& $script:Read $_), '\]\((?!https?:)([^)#]*)(?:#([^)]+))?\)')) {
            $target = if ($link.Groups[1].Value) { $link.Groups[1].Value } else { $_ }
            Join-Path $script:AppRoot $target | Should -Exist
            if ($link.Groups[2].Success) {
                $anchors = [regex]::Matches((& $script:Read $target), '(?m)^#+ (.+?)\s*$') | ForEach-Object { ($_.Groups[1].Value.ToLowerInvariant() -replace '[^\w\- ]', '') -replace ' ', '-' }
                $link.Groups[2].Value | Should -BeIn @($anchors)
            }
        }
    }
}
