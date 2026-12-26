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
    $border = { param($Name) '<w:' + $Name + ' w:val="single" w:sz="4" w:space="0" w:color="C5CDD8"/>' }
    return '<w:styles ' + $script:IadWordNamespace + '><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="' + $Language + '"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="100" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
    (& $style 'Title' 'Title' '<w:spacing w:before="2400" w:after="80"/>' '<w:b/><w:color w:val="1F3A5F"/><w:sz w:val="56"/>') +
    (& $style 'Subtitle' 'Subtitle' '<w:spacing w:after="360"/>' '<w:color w:val="4A5B70"/><w:sz w:val="28"/>') +
    (& $style 'Mark' 'Document mark' '<w:spacing w:after="360"/>' '<w:b/><w:color w:val="9A3412"/><w:sz w:val="26"/>') +
    (& $style 'Heading1' 'heading 1' '<w:keepNext/><w:keepLines/><w:spacing w:before="480" w:after="160"/><w:outlineLvl w:val="0"/>' '<w:b/><w:color w:val="1F3A5F"/><w:sz w:val="34"/>' 'Normal' 'Normal') +
    (& $style 'Heading2' 'heading 2' '<w:keepNext/><w:keepLines/><w:spacing w:before="320" w:after="100"/><w:outlineLvl w:val="1"/>' '<w:b/><w:color w:val="1F3A5F"/><w:sz w:val="27"/>' 'Normal' 'Normal') +
    (& $style 'Heading3' 'heading 3' '<w:keepNext/><w:keepLines/><w:spacing w:before="280" w:after="60"/><w:outlineLvl w:val="2"/>' '<w:b/><w:color w:val="33475B"/><w:sz w:val="23"/>' 'Normal' 'Normal') +
    (& $style 'ContentsTitle' 'Contents title' '<w:keepNext/><w:pageBreakBefore/><w:spacing w:after="160"/>' '<w:b/><w:color w:val="1F3A5F"/><w:sz w:val="34"/>') +
    (& $style 'TOC1' 'toc 1' '<w:spacing w:before="120" w:after="40"/>' '<w:b/>') +
    (& $style 'TOC2' 'toc 2' '<w:spacing w:after="20"/><w:ind w:left="300"/>' '') +
    (& $style 'Meta' 'Object line' '<w:keepNext/><w:spacing w:after="80"/>' '<w:color w:val="4A5B70"/>') +
    (& $style 'Step' 'Step' '<w:spacing w:after="40"/><w:ind w:left="560" w:hanging="280"/>' '') +
    (& $style 'Note' 'Note' '<w:spacing w:before="120"/>' '<w:i/><w:color w:val="4A5B70"/><w:sz w:val="19"/>') +
    (& $style 'TableHead' 'Table head' '<w:keepNext/><w:spacing w:before="50" w:after="50" w:line="240" w:lineRule="auto"/>' '<w:b/><w:color w:val="FFFFFF"/><w:sz w:val="19"/>') +
    (& $style 'TableText' 'Table text' '<w:spacing w:before="40" w:after="40" w:line="240" w:lineRule="auto"/>' '<w:sz w:val="19"/>') +
    (& $style 'AfterTable' 'After table' '<w:spacing w:after="60" w:line="120" w:lineRule="exact"/>' '<w:sz w:val="8"/>') +
    (& $style 'Header' 'header' '<w:spacing w:after="0"/>' '<w:color w:val="4A5B70"/><w:sz w:val="17"/>') +
    (& $style 'Footer' 'footer' '<w:spacing w:after="0"/><w:jc w:val="right"/>' '<w:color w:val="4A5B70"/><w:sz w:val="17"/>') +
    '<w:style w:type="table" w:styleId="IadTable"><w:name w:val="Assessment table"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders>' + (-join ('top', 'left', 'bottom', 'right', 'insideH', 'insideV' | ForEach-Object { & $border $_ })) + '</w:tblBorders></w:tblPr><w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="1F3A5F"/></w:tcPr></w:tblStylePr></w:style></w:styles>'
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
    $word = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
    $parts = [ordered]@{
        '[Content_Types].xml'          = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="' + $word + 'document.main+xml"/><Override PartName="/word/styles.xml" ContentType="' + $word + 'styles+xml"/><Override PartName="/word/settings.xml" ContentType="' + $word + 'settings+xml"/><Override PartName="/word/header1.xml" ContentType="' + $word + 'header+xml"/><Override PartName="/word/footer1.xml" ContentType="' + $word + 'footer+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>'
        '_rels/.rels'                  = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + $relation + '/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'
        'docProps/core.xml'            = Get-IadCorePart -Title $Document.Title
        'word/_rels/document.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + $relation + '/styles" Target="styles.xml"/><Relationship Id="rId2" Type="' + $relation + '/settings" Target="settings.xml"/><Relationship Id="rId3" Type="' + $relation + '/header" Target="header1.xml"/><Relationship Id="rId4" Type="' + $relation + '/footer" Target="footer1.xml"/></Relationships>'
        'word/styles.xml'              = Get-IadWordStyle -Language $Document.Language
        'word/settings.xml'            = '<w:settings ' + $script:IadWordNamespace + '><w:zoom w:percent="100"/><w:defaultTabStop w:val="708"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'
        'word/header1.xml'             = '<w:hdr ' + $script:IadWordNamespace + '><w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>' + (Get-IadWordRun -Text $Document.Header -Todo $Document.Todo) + '</w:p></w:hdr>'
        'word/footer1.xml'             = '<w:ftr ' + $script:IadWordNamespace + '><w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr>' + (Get-IadWordRun -Text ($Document.PageLabel + ' ') -Todo $Document.Todo) + '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>'
        'word/document.xml'            = '<w:document ' + $script:IadWordNamespace + '><w:body>' + $body.ToString() + '<w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:footerReference w:type="default" r:id="rId4"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1300" w:right="1134" w:bottom="1134" w:left="1134" w:header="600" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>'
    }
    Save-IadPackage -Parts $parts -Path $Path
}

Export-ModuleMember -Function 'Save-IadWordFile'
