#Requires -Version 7.5
<#
.SYNOPSIS
    Excel files of Smart Intune Assessment & Design. Every cell is a text: nothing can run as a formula.

.VERSION
    1.0.0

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
    $link = [string](Get-IadObjectPropertyOrDefault $Sheet 'LinkUrl' '')
    $linked = ''
    $builder = [Text.StringBuilder]::new()
    [void]$builder.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="A1:' + $last + $end + '"/><sheetViews><sheetView' + $(if ($Selected) { ' tabSelected="1"' } else { '' }) + ' workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A3" sqref="A3"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>')
    for ($i = 0; $i -lt $Sheet.Widths.Count; $i++) { [void]$builder.Append('<col min="' + ($i + 1) + '" max="' + ($i + 1) + '" width="' + $Sheet.Widths[$i] + '" customWidth="1"/>') }
    [void]$builder.Append('</cols><sheetData><row r="1"><c r="A1" s="3" t="inlineStr"><is><t xml:space="preserve">' + (ConvertTo-IadCellText $Sheet.Note) + '</t></is></c></row>')
    $number = 2
    foreach ($row in @(, $Sheet.Columns) + $Sheet.Rows) {
        [void]$builder.Append('<row r="' + $number + '">')
        for ($i = 0; $i -lt $Sheet.Columns.Count; $i++) {
            $text = if ($i -lt $row.Count) { [string]$row[$i] } else { '' }
            $style = if ($number -eq 2) { 1 } elseif ($i -eq $Sheet.Highlight -and $text -eq 'P1') { 4 } elseif ($i -eq $Sheet.Highlight -and $text -eq 'P2') { 5 } elseif ($link -and $text -ceq $link) { 6 } else { 2 }
            if ($style -eq 6) { $linked = (Get-IadColumnName $i) + $number }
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
    if ($linked) { [void]$builder.Append('<hyperlinks><hyperlink ref="' + $linked + '" r:id="rId1"/></hyperlinks>') }
    # Excel prints no active link: the address is written as a text. '&' starts a code of the footer.
    $footer = '&L' + (Get-IadCopyright) + ' - ' + (Get-IadSite).Text + '&R&P / &N'
    [void]$builder.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape"/><headerFooter><oddFooter>' + (ConvertTo-IadXmlText $footer) + '</oddFooter></headerFooter></worksheet>')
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
        $url = [string](Get-IadObjectPropertyOrDefault $sheet 'LinkUrl' '')
        if ($url) { $parts["xl/worksheets/_rels/sheet$number.xml.rels"] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + $relation + '/hyperlink" Target="' + (ConvertTo-IadXmlText $url) + '" TargetMode="External"/></Relationships>' }
    }
    $parts['[Content_Types].xml'] = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="' + $excel + 'sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="' + $excel + 'styles+xml"/><Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' + $types + '</Types>'
    $parts['_rels/.rels'] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + $relation + '/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'
    $parts['docProps/core.xml'] = Get-IadCorePart -Title $Title
    $parts['xl/_rels/workbook.xml.rels'] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $relations + '<Relationship Id="rId' + ($Sheets.Count + 1) + '" Type="' + $relation + '/styles" Target="styles.xml"/><Relationship Id="rId' + ($Sheets.Count + 2) + '" Type="' + $relation + '/theme" Target="theme/theme1.xml"/></Relationships>'
    $parts['xl/theme/theme1.xml'] = Get-IadThemePart
    $parts['xl/workbook.xml'] = '<workbook xmlns="' + $main + '" xmlns:r="' + $relation + '"><bookViews><workbookView activeTab="0"/></bookViews><sheets>' + $list + '</sheets><definedNames>' + $names + '</definedNames></workbook>'
    $theme = Get-IadTheme
    # Numbers of the theme colors in Excel.
    $color = @{ lt1 = 0; dk1 = 1; lt2 = 2; dk2 = 3; accent5 = 8; hlink = 10 }
    $font = { param($Key, $Format = '') '<font>' + $Format + '<sz val="10"/><color theme="' + $color[$Key] + '"/><name val="' + $theme.TextFont + '"/><family val="2"/><scheme val="minor"/></font>' }
    $fill = { param($Color) '<fill><patternFill patternType="solid"><fgColor ' + $Color + '/><bgColor indexed="64"/></patternFill></fill>' }
    $line = '<{0} style="thin"><color theme="' + $color.lt2 + '"/></{0}>'
    $cell = '<alignment vertical="top" wrapText="1"/></xf>'
    # Styles: 1 head, 2 text, 3 note, 4 P1, 5 P2, 6 link. quotePrefix keeps a text such as =1+1 a text when the cell is edited.
    $parts['xl/styles.xml'] = '<styleSheet xmlns="' + $main + '"><fonts count="5">' + (& $font 'dk1') + (& $font 'lt1' '<b/>') + (& $font 'accent5' '<i/>') + (& $font 'dk1' '<b/>') + (& $font 'hlink' '<u/>') + '</fonts><fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' + (& $fill ('theme="' + $color.dk2 + '"')) + (& $fill ('rgb="FF' + $theme.DangerSoft + '"')) + (& $fill ('rgb="FF' + $theme.WarningSoft + '"')) + '</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>' + (-join ('left', 'right', 'top', 'bottom' | ForEach-Object { $line -f $_ })) + '<diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="7"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="49" fontId="1" fillId="2" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' + $cell + '<xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" quotePrefix="1" applyNumberFormat="1" applyBorder="1" applyAlignment="1">' + $cell + '<xf numFmtId="49" fontId="2" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/><xf numFmtId="49" fontId="3" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' + $cell + '<xf numFmtId="49" fontId="3" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' + $cell + '<xf numFmtId="49" fontId="4" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1">' + $cell + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    Save-IadPackage -Parts $parts -Path $Path
}

Export-ModuleMember -Function 'Save-IadExcelFile'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDUgcMYGy4Fbko3
# 1m6Sh0LlOgycd+qf4W42+xmbPG8hX6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIIpVUazxmpNCeVp+qQBuxJ1a+oga+L9JSuzXEwAj8DwEMA0GCSqG
# SIb3DQEBAQUABIIBgK7LXvFJbOmbYdYTicqFBgnuZCsDsyqFrYO3+1LuxfE74JLv
# 81FJteOn/iH7IfYYhLbh0ttju3Ld12RIgsY93OV1gRdOPEkzQkqjjfKUfCmZpYuD
# Fsp/B88ZR3ynuvSlq+vk9AVJ3K9cYNYoXm32gmb3qWZ5//vVsamNvPVH44LqXB6F
# j9j83V4H9KnprTp6ESdQneB5muYnWDs9QEPnTox6yz3FACQuma1AX7yU0Tbbayy1
# TMmyGiAdy55cXn66cLNgKctkJoZHxpZH4Yz2lk3rq/IHkdWZJK1ZZALWsDX3uchz
# 3tuFfyAs4ZF5IfmM9RBtuzmX377pnAti6sW8382dyXoNOj2+GP67IwIOKZW1c0wl
# iFwroWg3SqUJm/rOmPkqIi4wQyp42R5HMbTmWXKR5FH+HAbqRPFtRApFmY2s6Has
# f+v2AAVjkc3m9BBT4ubJOPWDfl6Ckyw45Utchph5fKRCNac9CbBBnGLYSxXED5kR
# DBCEOA1f65c1HtgVgKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcyMDI3
# MzBaMC8GCSqGSIb3DQEJBDEiBCBkRunbCgL0ULEZG5vI31VeFBQZwrjeL132hrcI
# R8dChDANBgkqhkiG9w0BAQEFAASCAgAB/t4Fue1KhUUHoupjSuAhSm8LanEkKDTm
# UJ7m26fQVEsUlMuZg6g/T3nskeCKxJCQEWOmnOzb7VVr1k3veBcvu3/oxtq1u4xn
# ABepnGi3UZ1Uk7gadTpxHYcoqSFD6Zlkjeibue3uNHcOXz4ocUrjgB2Uf6K7ykGg
# VyM/7qWYFnXCn0J/8eN6ZND2pzcg9JNFAPQTr34/hdvcIKhzSq8SalqmmCYlWpgu
# SJvQyWMz75TsIgjsIPdE/UH8243/MWsJkPoOHWMXLOkhKfKTttZjQkyAV6e2WML/
# VQtxLVkaz9EENPycWfqXqa+D3lCE35g+i/H79h9eNSsmsFFqsfimuFY1UyDuZ7pk
# c7fXvDSyrefhYYCGR3lUNnFRWA/e5SxEXBgiA83I8QDectO7EQR43XdXbOjDQai4
# xUBVCtB9aE5CiM1LaVny7tQyrQxmZrU1TQ9HxUZtoZcSCOzcc/uEI1rhIgAo8wrW
# iafI7EwPjkvJS4F56QjBbv9VNNEw29i4/+3Ry2Iy3/SdfirzON6Epbk3q7gQBDKH
# FkmQqMYHYFb18z8kdE1otDDL8dksC8kflHGXwmsr/u3vaKBvUpj3JJmIFOeLqR8X
# y6DIs5riZDnf/k1egU96b0SjcMgfrVrF3n7KnER2Y8kH+DMfN45Xh5LO/u3m3CoO
# CLELz5ubNA==
# SIG # End signature block
