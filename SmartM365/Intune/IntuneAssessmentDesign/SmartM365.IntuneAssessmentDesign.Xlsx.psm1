#Requires -Version 7.5
<#
.SYNOPSIS
    Excel files of Smart Intune Assessment & Design. Every cell is a text: nothing can run as a formula.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Ooxml.psm1') -Scope Local

function Get-IadColumnName {
    [OutputType([string])]
    param([int]$Index)
    $name = ''
    for ($n = $Index + 1; $n -gt 0; $n = [Math]::Floor(($n - 1) / 26)) { $name = [string][char](65 + (($n - 1) % 26)) + $name }
    return $name
}

function ConvertTo-IadCellText {
    [OutputType([string])]
    param([AllowNull()][AllowEmptyString()][string]$Text)
    $value = [string]$Text
    # Limit of an Excel cell.
    if ($value.Length -gt 32767) { $value = $value.Substring(0, 32764) + '...' }
    # Excel reads _x0041_ as a character code.
    return (ConvertTo-IadXmlText ([regex]::Replace($value.Replace("`r`n", "`n"), '_(?=x[0-9A-Fa-f]{4}_)', '_x005F_')))
}

function Get-IadSheetPart {
    [OutputType([string])]
    param($Sheet, [bool]$Selected)
    $last = Get-IadColumnName ($Sheet.Columns.Count - 1)
    $end = 2 + $Sheet.Rows.Count
    $builder = [Text.StringBuilder]::new()
    [void]$builder.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:' + $last + $end + '"/><sheetViews><sheetView' + $(if ($Selected) { ' tabSelected="1"' } else { '' }) + ' workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A3" sqref="A3"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>')
    for ($i = 0; $i -lt $Sheet.Widths.Count; $i++) { [void]$builder.Append('<col min="' + ($i + 1) + '" max="' + ($i + 1) + '" width="' + $Sheet.Widths[$i] + '" customWidth="1"/>') }
    [void]$builder.Append('</cols><sheetData><row r="1"><c r="A1" s="3" t="inlineStr"><is><t xml:space="preserve">' + (ConvertTo-IadCellText $Sheet.Note) + '</t></is></c></row>')
    $number = 2
    foreach ($row in @(, $Sheet.Columns) + $Sheet.Rows) {
        [void]$builder.Append('<row r="' + $number + '">')
        for ($i = 0; $i -lt $Sheet.Columns.Count; $i++) {
            $text = if ($i -lt $row.Count) { [string]$row[$i] } else { '' }
            $style = if ($number -eq 2) { 1 } elseif ($i -eq $Sheet.Highlight -and $text -eq 'P1') { 4 } elseif ($i -eq $Sheet.Highlight -and $text -eq 'P2') { 5 } else { 2 }
            [void]$builder.Append('<c r="' + (Get-IadColumnName $i) + $number + '" s="' + $style + '" t="inlineStr"><is><t xml:space="preserve">' + (ConvertTo-IadCellText $text) + '</t></is></c>')
        }
        [void]$builder.Append('</row>')
        $number++
    }
    [void]$builder.Append('</sheetData><autoFilter ref="A2:' + $last + [Math]::Max(3, $end) + '"/>')
    if ($Sheet.Lists.Count -gt 0 -and $Sheet.Rows.Count -gt 0) {
        [void]$builder.Append('<dataValidations count="' + $Sheet.Lists.Count + '">')
        foreach ($index in ($Sheet.Lists.Keys | Sort-Object)) {
            $name = Get-IadColumnName $index
            [void]$builder.Append('<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="' + $name + '3:' + $name + $end + '"><formula1>' + (ConvertTo-IadXmlText ('"' + ($Sheet.Lists[$index] -join ',') + '"')) + '</formula1></dataValidation>')
        }
        [void]$builder.Append('</dataValidations>')
    }
    [void]$builder.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape"/></worksheet>')
    return $builder.ToString()
}

function Save-IadExcelFile {
    <#
    .SYNOPSIS
        Writes sheets to an .xlsx file: note, filters, frozen rows and choice lists.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][object[]]$Sheets, [Parameter(Mandatory = $true)][string]$Title, [Parameter(Mandatory = $true)][string]$Path)
    $relation = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $excel = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
    $types = ''; $relations = ''; $list = ''; $names = ''
    $parts = [ordered]@{ '[Content_Types].xml' = '' }
    for ($i = 0; $i -lt $Sheets.Count; $i++) {
        $number = $i + 1
        $sheet = $Sheets[$i]
        $types += '<Override PartName="/xl/worksheets/sheet' + $number + '.xml" ContentType="' + $excel + 'worksheet+xml"/>'
        $relations += '<Relationship Id="rId' + $number + '" Type="' + $relation + '/worksheet" Target="worksheets/sheet' + $number + '.xml"/>'
        $list += '<sheet name="' + (ConvertTo-IadXmlText $sheet.Name) + '" sheetId="' + $number + '" r:id="rId' + $number + '"/>'
        $names += '<definedName name="_xlnm._FilterDatabase" localSheetId="' + $i + '" hidden="1">' + (ConvertTo-IadXmlText ("'" + $sheet.Name.Replace("'", "''") + "'!`$A`$2:`$" + (Get-IadColumnName ($sheet.Columns.Count - 1)) + '$' + [Math]::Max(3, 2 + $sheet.Rows.Count))) + '</definedName>'
        $parts["xl/worksheets/sheet$number.xml"] = Get-IadSheetPart -Sheet $sheet -Selected ($i -eq 0)
    }
    $parts['[Content_Types].xml'] = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="' + $excel + 'sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="' + $excel + 'styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' + $types + '</Types>'
    $parts['_rels/.rels'] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + $relation + '/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'
    $parts['docProps/core.xml'] = Get-IadCorePart -Title $Title
    $parts['xl/_rels/workbook.xml.rels'] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $relations + '<Relationship Id="rId' + ($Sheets.Count + 1) + '" Type="' + $relation + '/styles" Target="styles.xml"/></Relationships>'
    $parts['xl/workbook.xml'] = '<workbook xmlns="' + $main + '" xmlns:r="' + $relation + '"><bookViews><workbookView activeTab="0"/></bookViews><sheets>' + $list + '</sheets><definedNames>' + $names + '</definedNames></workbook>'
    $fill = { param($Color) '<fill><patternFill patternType="solid"><fgColor rgb="FF' + $Color + '"/><bgColor indexed="64"/></patternFill></fill>' }
    $line = '<{0} style="thin"><color rgb="FFC5CDD8"/></{0}>'
    $cell = '<alignment vertical="top" wrapText="1"/></xf>'
    # Styles: 1 head, 2 text, 3 note, 4 P1, 5 P2. quotePrefix keeps a text such as =1+1 a text when the cell is edited.
    $parts['xl/styles.xml'] = '<styleSheet xmlns="' + $main + '"><fonts count="4"><font><sz val="10"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font><font><i/><sz val="10"/><color rgb="FF4A5B70"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="10"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' + (& $fill '1F3A5F') + (& $fill 'F8D2CC') + (& $fill 'FCE8C5') + '</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>' + (-join ('left', 'right', 'top', 'bottom' | ForEach-Object { $line -f $_ })) + '<diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="49" fontId="1" fillId="2" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' + $cell + '<xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" quotePrefix="1" applyNumberFormat="1" applyBorder="1" applyAlignment="1">' + $cell + '<xf numFmtId="49" fontId="2" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/><xf numFmtId="49" fontId="3" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' + $cell + '<xf numFmtId="49" fontId="3" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' + $cell + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    Save-IadPackage -Parts $parts -Path $Path
}

Export-ModuleMember -Function 'Save-IadExcelFile'
