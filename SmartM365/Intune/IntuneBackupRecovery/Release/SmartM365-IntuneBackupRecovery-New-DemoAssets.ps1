#Requires -Version 7.5
<#
.SYNOPSIS
    Regenerates the local DemoAssets of Smart Intune Backup & Recovery from the offline demo.

.DESCRIPTION
    Runs the demonstration scenario of the three windows (-Demo -SmokeTest -CaptureFolder), one
    after the other: home, backup and restore, backup viewer. Fictional data only, no Graph request,
    nothing written outside temporary folders and the logs. Each window is rendered after its main
    steps and the demonstration reports are copied.

    Output: DemoAssets\<date>\ with Home\, GUI\, Viewer\, Reports\, Website\ (captures renamed for the site),
    index.html, SHA256SUMS.txt and manifest.json.txt (capture date, tool version, source hashes,
    asset hashes). DemoAssets\index.html and manifest.json.txt point to the newest set; older
    sets are kept. DemoAssets is ignored by Git: never stage it or publish it in a release.

    The temporary demonstration folder is created under the public documents folder so the
    captured paths show no user or computer name.

.VERSION
    0.4.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com

.EXAMPLE
    pwsh -NoProfile -File .\Release\SmartM365-IntuneBackupRecovery-New-DemoAssets.ps1
#>
[CmdletBinding()]
param(
    [string]$CaptureDate = (Get-Date -Format 'yyyy-MM-dd'),
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$packageRoot = Split-Path -Parent $PSScriptRoot
$windows = [ordered]@{
    Home   = Join-Path $packageRoot 'SmartM365-IntuneBackupRecovery-Home.ps1'
    GUI    = Join-Path $packageRoot 'SmartM365-IntuneBackupRecovery-GUI.ps1'
    Viewer = Join-Path $packageRoot 'SmartM365-IntuneBackupRecovery-Viewer.ps1'
}
$assetRoot = Join-Path $packageRoot 'DemoAssets'
$setRoot = Join-Path $assetRoot $CaptureDate
if ((Test-Path -LiteralPath $setRoot) -and -not $Force) { throw "DemoAssets set already exists (use -Force to replace): $setRoot" }
if (Test-Path -LiteralPath $setRoot) { Remove-Item -LiteralPath $setRoot -Recurse -Force }
foreach ($window in $windows.Keys) { [void][IO.Directory]::CreateDirectory((Join-Path $setRoot $window)) }

$neutralTemp = Join-Path ([Environment]::GetFolderPath('CommonDocuments')) 'SmartM365-Demo'
[void][IO.Directory]::CreateDirectory($neutralTemp)
$previousTemp = $env:TEMP
$previousTmp = $env:TMP
try {
    $env:TEMP = $neutralTemp
    $env:TMP = $neutralTemp
    $pwsh = (Get-Process -Id $PID).Path
    foreach ($window in $windows.Keys) {
        & $pwsh -NoProfile -STA -ExecutionPolicy Bypass -File $windows[$window] -Demo -SmokeTest -CaptureFolder (Join-Path $setRoot $window) | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "The demonstration scenario of $window failed (exit code $LASTEXITCODE). See its log." }
    }
}
finally {
    $env:TEMP = $previousTemp
    $env:TMP = $previousTmp
    if ((Test-Path -LiteralPath $neutralTemp) -and -not @(Get-ChildItem -LiteralPath $neutralTemp -Force).Count) { Remove-Item -LiteralPath $neutralTemp -Force }
}

$reportSource = Join-Path $setRoot 'GUI\Reports'
if (Test-Path -LiteralPath $reportSource) { Move-Item -LiteralPath $reportSource -Destination (Join-Path $setRoot 'Reports') }

$website = [ordered]@{
    'Home\01-home.png'                = 'smart-intune-backup-recovery-demo-home.png'
    'GUI\01-backup-encrypted.png'     = 'smart-intune-backup-recovery-demo.png'
    'GUI\02-backup-explorer.png'      = 'smart-intune-backup-recovery-demo-explorer.png'
    'GUI\04-restore-plan.png'         = 'smart-intune-backup-recovery-demo-restore-plan.png'
    'GUI\05-restore-result.png'       = 'smart-intune-backup-recovery-demo-restore-result.png'
    'GUI\06-runs-rollback.png'        = 'smart-intune-backup-recovery-demo-rollback.png'
    'Viewer\02-overview.png'          = 'smart-intune-backup-recovery-demo-viewer.png'
    'Viewer\05-object-properties.png' = 'smart-intune-backup-recovery-demo-viewer-properties.png'
    'Viewer\03-health.png'            = 'smart-intune-backup-recovery-demo-viewer-health.png'
}
$websiteFolder = Join-Path $setRoot 'Website'
[void][IO.Directory]::CreateDirectory($websiteFolder)
foreach ($name in $website.Keys) {
    $source = Join-Path $setRoot $name
    if (-not (Test-Path -LiteralPath $source)) { throw "Capture missing: $name" }
    Copy-Item -LiteralPath $source -Destination (Join-Path $websiteFolder $website[$name])
}

# The captures must not show a user profile path or this computer's name.
$forbidden = @($env:USERNAME, $env:COMPUTERNAME) | Where-Object { $_ }
foreach ($report in @(Get-ChildItem -LiteralPath $setRoot -Recurse -Filter '*.html' -File)) {
    $text = [IO.File]::ReadAllText($report.FullName)
    foreach ($word in $forbidden) { if ($text.IndexOf($word, [StringComparison]::OrdinalIgnoreCase) -ge 0) { throw "Report $($report.Name) contains a local name." } }
}

$files = @(Get-ChildItem -LiteralPath $setRoot -Recurse -File | Sort-Object FullName)
$hashes = foreach ($file in $files) {
    [ordered]@{ path = $file.FullName.Substring($setRoot.Length + 1).Replace('\', '/'); sha256 = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash.ToLowerInvariant(); bytes = $file.Length }
}
$sourceFiles = @($windows.Values) + @((Join-Path $packageRoot 'SmartM365.IntuneBackupRecovery.Demo.ps1'), (Join-Path $packageRoot 'SmartM365.IntuneBackupRecovery.Viewer.Demo.ps1'), (Join-Path $packageRoot 'Tests\Fixtures\FakeTenant.json'))
Import-Module (Join-Path $packageRoot 'SmartM365.IntuneBackupRecovery.Core.psm1') -Force
$tool = Get-IbrToolInfo
$manifest = [ordered]@{
    product        = 'Smart Intune Backup & Recovery'
    tool_version   = $tool.ToolVersion
    capture_date   = $CaptureDate
    captured_utc   = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ')
    capture_method = 'WPF render tree of the demonstration scenario of the three windows (-Demo -SmokeTest -CaptureFolder): simulated tenants Contoso (demo) and Fabrikam (demo) and fictional backups built from the anonymized fixture; no Graph request.'
    sources        = @(foreach ($source in $sourceFiles) { [ordered]@{ path = $source.Substring($packageRoot.Length + 1).Replace('\', '/'); sha256 = (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash.ToLowerInvariant() } })
    files          = @($hashes)
}
$json = $manifest | ConvertTo-Json -Depth 5
[IO.File]::WriteAllText((Join-Path $setRoot 'manifest.json.txt'), $json, [Text.UTF8Encoding]::new($false))
[IO.File]::WriteAllText((Join-Path $setRoot 'SHA256SUMS.txt'), ((@($hashes | ForEach-Object { '{0}  {1}' -f $_.sha256, $_.path }) -join "`n") + "`n"), [Text.UTF8Encoding]::new($false))

$title = 'Smart Intune Backup &amp; Recovery DEMO'
$headings = @{ Home = 'Home window'; GUI = 'Backup and restore'; Viewer = 'Backup viewer' }
$tiles = foreach ($window in $windows.Keys) {
    '<h2>{0}</h2>' -f $headings[$window]
    foreach ($file in @(Get-ChildItem -LiteralPath (Join-Path $setRoot $window) -Filter '*.png' | Sort-Object Name)) {
        '<figure><img src="{0}/{1}" alt="{1}"><figcaption>{1}</figcaption></figure>' -f $window, $file.Name
    }
}
$reportLinks = foreach ($file in @(Get-ChildItem -LiteralPath (Join-Path $setRoot 'Reports') -Filter '*.html' -ErrorAction SilentlyContinue | Sort-Object Name)) {
    '<li><a href="Reports/{0}">{0}</a></li>' -f $file.Name
}
$style = '<style>body{font:16px Segoe UI;background:#f5f8fb;color:#0f2a44;margin:24px}figure{margin:0 0 28px}img{max-width:100%;border:1px solid #c8d6e5}</style>'
$page = '<!doctype html><meta charset="utf-8"><title>{0}</title>{1}<h1>{0} {2}</h1><p>DEMO mode with fictional sample data. No tenant was connected. Captured {3}.</p>{4}<h2>Reports</h2><ul>{5}</ul>' -f $title, $style, $tool.ToolVersion, $CaptureDate, ($tiles -join ''), ($reportLinks -join '')
[IO.File]::WriteAllText((Join-Path $setRoot 'index.html'), $page, [Text.UTF8Encoding]::new($false))
[IO.File]::WriteAllText((Join-Path $assetRoot 'index.html'), ('<!doctype html><meta charset="utf-8"><title>{0}</title><p><a href="{1}/index.html">Current set: {1}</a></p>' -f $title, $CaptureDate), [Text.UTF8Encoding]::new($false))
[IO.File]::WriteAllText((Join-Path $assetRoot 'manifest.json.txt'), $json, [Text.UTF8Encoding]::new($false))
Write-Output ('DemoAssets {0}: {1} file(s) in {2}' -f $CaptureDate, $files.Count, $setRoot)
