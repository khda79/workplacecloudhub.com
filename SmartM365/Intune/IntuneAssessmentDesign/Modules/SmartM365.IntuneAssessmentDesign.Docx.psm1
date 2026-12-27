#Requires -Version 7.5
<#
.SYNOPSIS
    Word files of Smart Intune Assessment & Design, written without any other component.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Ooxml.psm1') -Scope Local

$script:IadWordNamespace = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
$script:IadPageWidth = 9638

function Get-IadWordRun {
    # Text of a paragraph; the fields to complete are highlighted.
    [OutputType([string])]
    param([AllowEmptyString()][string]$Text, [string]$Todo)
    $builder = [Text.StringBuilder]::new()
    foreach ($part in [regex]::Split($Text, '(' + [regex]::Escape($Todo) + ')')) {
        if (-not $part) { continue }
        $format = if ($part -ceq $Todo) { '<w:rPr><w:highlight w:val="yellow"/></w:rPr>' } else { '' }
        $lines = $part -split "`r?`n"
        for ($i = 0; $i -lt $lines.Count; $i++) { [void]$builder.Append('<w:r>' + $format + $(if ($i -gt 0) { '<w:br/>' } else { '' }) + '<w:t xml:space="preserve">' + (ConvertTo-IadXmlText $lines[$i]) + '</w:t></w:r>') }
    }
    return $builder.ToString()
}

function Get-IadWordTable {
    [OutputType([string])]
    param($Block, [string]$Todo)
    $total = ($Block.Widths | Measure-Object -Sum).Sum
    $widths = @($Block.Widths | ForEach-Object { [int][Math]::Floor($script:IadPageWidth * $_ / $total) })
    $builder = [Text.StringBuilder]::new()
    [void]$builder.Append('<w:tbl><w:tblPr><w:tblStyle w:val="IadTable"/><w:tblW w:w="' + ($widths | Measure-Object -Sum).Sum + '" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblLook w:val="0020" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid>')
    foreach ($width in $widths) { [void]$builder.Append('<w:gridCol w:w="' + $width + '"/>') }
    [void]$builder.Append('</w:tblGrid>')
    $first = $true
    foreach ($row in @(, $Block.Columns) + $Block.Rows) {
        [void]$builder.Append('<w:tr><w:trPr><w:cantSplit/>' + $(if ($first) { '<w:tblHeader/>' } else { '' }) + '</w:trPr>')
        for ($i = 0; $i -lt $widths.Count; $i++) {
            $text = if ($i -lt $row.Count) { [string]$row[$i] } else { '' }
            [void]$builder.Append('<w:tc><w:tcPr><w:tcW w:w="' + $widths[$i] + '" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:pStyle w:val="' + $(if ($first) { 'TableHead' } else { 'TableText' }) + '"/></w:pPr>' + (Get-IadWordRun -Text $text -Todo $Todo) + '</w:p></w:tc>')
        }
        [void]$builder.Append('</w:tr>')
        $first = $false
    }
    # Word needs a paragraph after a table.
    [void]$builder.Append('</w:tbl><w:p><w:pPr><w:pStyle w:val="AfterTable"/></w:pPr></w:p>')
    return $builder.ToString()
}

function Get-IadWordContent {
    # Table of contents already filled, so that Word opens the file without a question.
    [OutputType([string])]
    param($Block, [object[]]$Headings)
    $builder = [Text.StringBuilder]::new()
    [void]$builder.Append('<w:p><w:pPr><w:pStyle w:val="ContentsTitle"/></w:pPr>' + (Get-IadWordRun -Text $Block.Text -Todo '[-]') + '</w:p>')
    $start = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \o "1-2" \h \z \u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    foreach ($heading in $Headings) {
        [void]$builder.Append('<w:p><w:pPr><w:pStyle w:val="TOC' + $heading.Level + '"/></w:pPr>' + $start + '<w:hyperlink w:anchor="' + $heading.Anchor + '" w:history="1">' + (Get-IadWordRun -Text $heading.Text -Todo '[-]') + '</w:hyperlink></w:p>')
        $start = ''
    }
    [void]$builder.Append('<w:p><w:pPr><w:pStyle w:val="Note"/></w:pPr><w:r><w:fldChar w:fldCharType="end"/></w:r>' + (Get-IadWordRun -Text $Block.Note -Todo '[-]') + '</w:p>')
    return $builder.ToString()
}

function Get-IadWordStyle {
    [OutputType([string])]
    param([string]$Language)
    $style = {
        param($Id, $Name, $Paragraph, $Run, $Based = 'Normal', $Next = '')
        '<w:style w:type="paragraph" w:styleId="' + $Id + '"><w:name w:val="' + $Name + '"/><w:basedOn w:val="' + $Based + '"/>' + $(if ($Next) { '<w:next w:val="' + $Next + '"/>' }) + '<w:qFormat/><w:pPr>' + $Paragraph + '</w:pPr><w:rPr>' + $Run + '</w:rPr></w:style>'
    }
    # A color of the theme, with its value for the programs that do not read themes.
    $colors = (Get-IadTheme).Colors
    $names = @{ dk1 = 'text1'; lt1 = 'background1'; dk2 = 'text2'; lt2 = 'background2'; accent1 = 'accent1'; accent2 = 'accent2'; accent5 = 'accent5'; accent6 = 'accent6'; hlink = 'hyperlink' }
    $color = { param($Key) '<w:color w:val="' + $colors[$Key] + '" w:themeColor="' + $names[$Key] + '"/>' }
    $line = { param($Name, $Key, $Size, $Space) '<w:' + $Name + ' w:val="single" w:sz="' + $Size + '" w:space="' + $Space + '" w:color="' + $colors[$Key] + '" w:themeColor="' + $names[$Key] + '"/>' }
    $head = '<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/>'
    return '<w:styles ' + $script:IadWordNamespace + '><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>' + (& $color 'dk1') + '<w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="' + $Language + '"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="100" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
    (& $style 'Title' 'Title' ('<w:pBdr>' + (& $line 'bottom' 'accent1' 18 8) + '</w:pBdr><w:spacing w:before="2400" w:after="160"/>') ($head + '<w:b/>' + (& $color 'dk2') + '<w:sz w:val="56"/>')) +
    (& $style 'Subtitle' 'Subtitle' '<w:spacing w:after="360"/>' ((& $color 'accent2') + '<w:sz w:val="28"/>')) +
    (& $style 'Mark' 'Document mark' '<w:spacing w:after="360"/>' ('<w:b/>' + (& $color 'accent6') + '<w:sz w:val="26"/>')) +
    (& $style 'Heading1' 'heading 1' '<w:keepNext/><w:keepLines/><w:spacing w:before="480" w:after="160"/><w:outlineLvl w:val="0"/>' ($head + '<w:b/>' + (& $color 'dk2') + '<w:sz w:val="34"/>') 'Normal' 'Normal') +
    (& $style 'Heading2' 'heading 2' '<w:keepNext/><w:keepLines/><w:spacing w:before="320" w:after="100"/><w:outlineLvl w:val="1"/>' ($head + '<w:b/>' + (& $color 'accent2') + '<w:sz w:val="27"/>') 'Normal' 'Normal') +
    (& $style 'Heading3' 'heading 3' '<w:keepNext/><w:keepLines/><w:spacing w:before="280" w:after="60"/><w:outlineLvl w:val="2"/>' ($head + '<w:b/>' + (& $color 'dk2') + '<w:sz w:val="23"/>') 'Normal' 'Normal') +
    (& $style 'ContentsTitle' 'Contents title' '<w:keepNext/><w:pageBreakBefore/><w:spacing w:after="160"/>' ($head + '<w:b/>' + (& $color 'dk2') + '<w:sz w:val="34"/>')) +
    (& $style 'TOC1' 'toc 1' '<w:spacing w:before="120" w:after="40"/>' '<w:b/>') +
    (& $style 'TOC2' 'toc 2' '<w:spacing w:after="20"/><w:ind w:left="300"/>' '') +
    (& $style 'Meta' 'Object line' '<w:keepNext/><w:spacing w:after="80"/>' (& $color 'accent5')) +
    (& $style 'Step' 'Step' '<w:spacing w:after="40"/><w:ind w:left="560" w:hanging="280"/>' '') +
    (& $style 'Note' 'Note' '<w:spacing w:before="120"/>' ('<w:i/>' + (& $color 'accent5') + '<w:sz w:val="18"/>')) +
    (& $style 'TableHead' 'Table head' '<w:keepNext/><w:spacing w:before="50" w:after="50" w:line="240" w:lineRule="auto"/>' ('<w:b/>' + (& $color 'lt1') + '<w:sz w:val="18"/>')) +
    (& $style 'TableText' 'Table text' '<w:spacing w:before="40" w:after="40" w:line="240" w:lineRule="auto"/>' '<w:sz w:val="18"/>') +
    (& $style 'AfterTable' 'After table' '<w:spacing w:after="60" w:line="120" w:lineRule="exact"/>' '<w:sz w:val="8"/>') +
    (& $style 'Header' 'header' '<w:spacing w:after="0"/>' ((& $color 'accent5') + '<w:sz w:val="17"/>')) +
    (& $style 'Footer' 'footer' ('<w:tabs><w:tab w:val="right" w:pos="' + $script:IadPageWidth + '"/></w:tabs><w:spacing w:after="0"/>') ((& $color 'accent5') + '<w:sz w:val="17"/>')) +
    '<w:style w:type="table" w:styleId="IadTable"><w:name w:val="Assessment table"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders>' + (-join ('top', 'left', 'bottom', 'right', 'insideH', 'insideV' | ForEach-Object { & $line $_ 'lt2' 4 0 })) + '</w:tblBorders></w:tblPr><w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="' + $colors.dk2 + '" w:themeFill="text2"/></w:tcPr></w:tblStylePr></w:style>' +
    '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr>' + (& $color 'hlink') + '<w:u w:val="single"/></w:rPr></w:style></w:styles>'
}

function Save-IadWordFile {
    <#
    .SYNOPSIS
        Writes a document model to a .docx file.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Document, [Parameter(Mandatory = $true)][string]$Path)
    $headings = [Collections.Generic.List[object]]::new()
    $anchors = @{}
    $number = 0
    foreach ($block in $Document.Blocks) {
        if ($block.Kind -ne 'Heading') { continue }
        $number++
        $anchor = '_Toc{0:d8}' -f $number
        $anchors[$block] = $number
        if ($block.Level -le 2) { $headings.Add([pscustomobject]@{ Level = $block.Level; Text = $block.Text; Anchor = $anchor }) }
    }
    $body = [Text.StringBuilder]::new()
    foreach ($block in $Document.Blocks) {
        switch ($block.Kind) {
            'Heading' {
                $id = $anchors[$block]
                [void]$body.Append('<w:p><w:pPr><w:pStyle w:val="Heading' + $block.Level + '"/>' + $(if ($block.NewPage) { '<w:pageBreakBefore/>' } else { '' }) + '</w:pPr><w:bookmarkStart w:id="' + $id + '" w:name="' + ('_Toc{0:d8}' -f $id) + '"/>' + (Get-IadWordRun -Text $block.Text -Todo $Document.Todo) + '<w:bookmarkEnd w:id="' + $id + '"/></w:p>')
            }
            'Text' { [void]$body.Append('<w:p><w:pPr><w:pStyle w:val="' + $block.Style + '"/></w:pPr>' + (Get-IadWordRun -Text $block.Text -Todo $Document.Todo) + '</w:p>') }
            'Table' { [void]$body.Append((Get-IadWordTable -Block $block -Todo $Document.Todo)) }
            'Contents' { [void]$body.Append((Get-IadWordContent -Block $block -Headings $headings.ToArray())) }
        }
    }
    $relation = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $site = Get-IadSite
    $word = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
    $parts = [ordered]@{
        '[Content_Types].xml'          = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="' + $word + 'document.main+xml"/><Override PartName="/word/styles.xml" ContentType="' + $word + 'styles+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/word/settings.xml" ContentType="' + $word + 'settings+xml"/><Override PartName="/word/header1.xml" ContentType="' + $word + 'header+xml"/><Override PartName="/word/footer1.xml" ContentType="' + $word + 'footer+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>'
        '_rels/.rels'                  = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + $relation + '/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'
        'docProps/core.xml'            = Get-IadCorePart -Title $Document.Title
        'word/_rels/document.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + $relation + '/styles" Target="styles.xml"/><Relationship Id="rId2" Type="' + $relation + '/settings" Target="settings.xml"/><Relationship Id="rId3" Type="' + $relation + '/header" Target="header1.xml"/><Relationship Id="rId4" Type="' + $relation + '/footer" Target="footer1.xml"/><Relationship Id="rId5" Type="' + $relation + '/theme" Target="theme/theme1.xml"/></Relationships>'
        # A link of the footer needs a relation of the footer: those of the document do not apply to it.
        'word/_rels/footer1.xml.rels'  = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + $relation + '/hyperlink" Target="' + (ConvertTo-IadXmlText $site.Url) + '" TargetMode="External"/></Relationships>'
        'word/theme/theme1.xml'        = Get-IadThemePart
        'word/styles.xml'              = Get-IadWordStyle -Language $Document.Language
        'word/settings.xml'            = '<w:settings ' + $script:IadWordNamespace + '><w:zoom w:percent="100"/><w:defaultTabStop w:val="708"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat><w:themeFontLang w:val="' + $Document.Language + '"/><w:clrSchemeMapping w:bg1="light1" w:t1="dark1" w:bg2="light2" w:t2="dark2" w:accent1="accent1" w:accent2="accent2" w:accent3="accent3" w:accent4="accent4" w:accent5="accent5" w:accent6="accent6" w:hyperlink="hyperlink" w:followedHyperlink="followedHyperlink"/></w:settings>'
        'word/header1.xml'             = '<w:hdr ' + $script:IadWordNamespace + '><w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>' + (Get-IadWordRun -Text $Document.Header -Todo $Document.Todo) + '</w:p></w:hdr>'
        'word/footer1.xml'             = '<w:ftr ' + $script:IadWordNamespace + '><w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr>' + (Get-IadWordRun -Text ((Get-IadCopyright) + ' - ') -Todo $Document.Todo) + '<w:hyperlink r:id="rId1" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>' + (ConvertTo-IadXmlText $site.Text) + '</w:t></w:r></w:hyperlink><w:r><w:tab/></w:r>' + (Get-IadWordRun -Text ($Document.PageLabel + ' ') -Todo $Document.Todo) + '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>'
        'word/document.xml'            = '<w:document ' + $script:IadWordNamespace + '><w:body>' + $body.ToString() + '<w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:footerReference w:type="default" r:id="rId4"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1300" w:right="1134" w:bottom="1134" w:left="1134" w:header="600" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>'
    }
    Save-IadPackage -Parts $parts -Path $Path
}

Export-ModuleMember -Function 'Save-IadWordFile'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDtTesgJz55kj4I
# kAexjaL/+AohVkHPP22YBRkPZ9uTeaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEINzcJ2shOcsWj0P6ZYt/x74WIDa7F4bpOfbq7xd4mEJ+MA0GCSqG
# SIb3DQEBAQUABIIBgLC2OExaTtMBh/zKbeJNUTJ0OUbXugF1y39rrZnUArY8hLKB
# z/iKE8QPKqhpj9t0Mhpi3tmxu3CfL1Xy+q5nJvDeevqOYOvRNRpqsBjWqf2NDIUq
# rEpusi0d2oVrztPT51h1xid7CW3gXGFhjN/iLNuY4q/qqlNEtB4DiESFM1OO58Mu
# jdsfA1GuHqKc7+mKhNUWc7I7c5PBL5LZDOQ+1faW0j18Ufs38paoy9po4hwLyYUH
# XBBhZwa2cUOokmz94vFJUDXv4rFaJW0EZ2X1hfD4199CRd1f24A+GU2ixNH82ZR0
# LI09RNSviMLL5K07OQnjyL0dlyGd7ximAXg1CpwzIhQdSf5AIVvz402ys4RJvBoc
# O9jgnJW956F6D4sbzCRbOY+snUQtLCyenGCzVu7nDAUoDE4JuTDmOGJr0v8ukLP6
# 5r7YLlKmdVTTi1BtZFjz48UrKI4RFmyVESTkZatrGrGGchxLHEZF8I2R/fqanmtR
# djN8wxfa4Uuo7AVIX6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcyMDI3
# MjlaMC8GCSqGSIb3DQEJBDEiBCAh3p5hF5eTB56TgqY71CCMXEBUos4PpJVs/1Fs
# fR3I0jANBgkqhkiG9w0BAQEFAASCAgBgWUSHCInXgGBbD0Y4/dj8h26JonOLEyo3
# fZP5zS9ikxxX3AlEnqyQG0vziLNA/B/uhmtSpgtishX1YNnzWhJWePlEGmX5p9wO
# J4h7zBzSE94KRRNCO2N++hUsy4tdjyfdJAWx2Su3KGFIllF10/QzNT3m2KmlAgfo
# jdbsE42q3M4dDNof2jnax5SWiKim/ruTCP7PNGJRHIjFda7rSCICI+GRv5GNYzsN
# oG5JUid7/dauAO+84ZyWdt2RNAsau1BCuuXjiskkeSTZSy0aJ9uduvpwQmvaOI2n
# Av5aORqDNJ54yEOABetmHNu3E1vfXAPxdzEZstrZzGo2FuTrMOl9WO6cIikVS8x9
# SkurEG/W+HbELRK5tbnCzxYEUzh+Dz7pOxEplkGQOVjIJkg7oYA/PmIHZatjjEnn
# BXpKRlijBllpGOcnuUL45YH3AI0CIHOhhxv+M80FzPdFBNymz1HtkwoCePdefOkA
# 8FRuPpnt+H4xYowodGgh0n3r9p/kHOe7fQv1rNlbGUli8Iru72SWWpkDPjt6Kojv
# aUa1ZJJ3jAwLQ97DQl7Kz1c+AMcQXR4PK0kLnOP0miDmyMF9H0r7PwQwUhFaVfMD
# nw5AoZrvvJx1JXb37Hlz5rQALRc3TCE7iaq9zbfYR2TYENwFHaj4HMR1qEyJYAUN
# 5TES6MPQwQ==
# SIG # End signature block
