#Requires -Version 7.5
<#
.SYNOPSIS
    Checks generated Word and Excel files: Open XML SDK validation, and opening in Word and Excel.

.DESCRIPTION
    Development only: the tool needs neither the SDK nor Office. Files are opened read-only, without
    repair. Returns one line for each check; the exit code is 1 when a check fails.

.EXAMPLE
    pwsh -File .\Tests\SmartM365-IntuneAssessmentDesign-OfficeCheck.ps1 -Path C:\Temp\Documents -SdkPath C:\Temp\sdk -Office

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Path,
    # Folder with DocumentFormat.OpenXml.dll and DocumentFormat.OpenXml.Framework.dll.
    [string]$SdkPath,
    [switch]$Office,
    [ValidateSet('.docx', '.xlsx')][string[]]$Extension = @('.docx', '.xlsx'),
    # Folder of PDF copies, to look at the result.
    [string]$PdfPath
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$files = @(Get-ChildItem -LiteralPath $Path -Recurse -File | Where-Object Extension -In $Extension)
if ($files.Count -eq 0) { throw 'No file to check.' }
$results = [Collections.Generic.List[object]]::new()
if ($SdkPath) {
    foreach ($name in 'DocumentFormat.OpenXml.Framework.dll', 'DocumentFormat.OpenXml.dll') { Add-Type -Path (Get-ChildItem -LiteralPath $SdkPath -Recurse -Filter $name | Where-Object FullName -Match 'net8\.0|^[^\\]*$' | Select-Object -First 1).FullName }
    foreach ($file in $files) {
        $detail = ''
        try {
            $package = if ($file.Extension -eq '.docx') { [DocumentFormat.OpenXml.Packaging.WordprocessingDocument]::Open($file.FullName, $false) } else { [DocumentFormat.OpenXml.Packaging.SpreadsheetDocument]::Open($file.FullName, $false) }
            try { $detail = (@([DocumentFormat.OpenXml.Validation.OpenXmlValidator]::new([DocumentFormat.OpenXml.FileFormatVersions]::Microsoft365).Validate($package) | Select-Object -First 5 | ForEach-Object { '{0} {1} {2}' -f $_.Part.Uri, $_.Path.XPath, $_.Description }) -join ' | ') }
            finally { $package.Dispose() }
        }
        catch { $detail = $_.Exception.Message }
        $results.Add([pscustomobject]@{ Check = 'SDK'; File = $file.Name; Valid = (-not $detail); Detail = $detail })
    }
}
if ($Office) {
    if ($PdfPath) { [void][IO.Directory]::CreateDirectory($PdfPath) }
    foreach ($kind in $Extension) {
        $group = @($files | Where-Object Extension -EQ $kind)
        if ($group.Count -eq 0) { continue }
        $application = if ($kind -eq '.docx') { New-Object -ComObject Word.Application } else { New-Object -ComObject Excel.Application }
        try {
            $application.Visible = $false
            $application.DisplayAlerts = if ($kind -eq '.docx') { 0 } else { $false }
            $application.AutomationSecurity = 3
            foreach ($file in $group) {
                $detail = ''
                $opened = $null
                try {
                    $missing = [Type]::Missing
                    if ($kind -eq '.docx') {
                        $opened = $application.Documents.Open($file.FullName, $false, $true, $false, $missing, $missing, $missing, $missing, $missing, $missing, $missing, $false, $false)
                        if ($opened.Paragraphs.Count -lt 2) { $detail = 'empty document' }
                        if ($PdfPath) { $opened.ExportAsFixedFormat((Join-Path $PdfPath ($file.BaseName + '.pdf')), 17) }
                    }
                    else {
                        $opened = $application.Workbooks.Open($file.FullName, 0, $true)
                        # Excel changes the title of a file it had to repair.
                        if ($application.ActiveWindow.Caption -notlike ($file.BaseName + '*') -or $application.ActiveWindow.Caption -match 'R[e\u00e9]par') { $detail = 'repaired: ' + $application.ActiveWindow.Caption }
                        $formulas = 0
                        foreach ($sheet in $opened.Worksheets) { if ($sheet.UsedRange.HasFormula -ne $false) { $formulas++ } }
                        if ($formulas) { $detail += " formulas in $formulas sheet(s)" }
                        if ($PdfPath) { $opened.ExportAsFixedFormat(0, (Join-Path $PdfPath ($file.BaseName + '-xlsx.pdf'))) }
                    }
                }
                catch { $detail = $_.Exception.Message }
                finally { if ($null -ne $opened) { $opened.Close($false) } }
                $results.Add([pscustomobject]@{ Check = 'Office'; File = $file.Name; Valid = (-not $detail); Detail = $detail })
            }
        }
        finally { $application.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($application) }
    }
}
$results | Format-Table -AutoSize -Wrap | Out-String -Width 220 | Write-Output
if (@($results | Where-Object { -not $_.Valid }).Count -gt 0) { exit 1 }
