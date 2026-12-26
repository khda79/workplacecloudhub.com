#Requires -Version 7.5
<#
.SYNOPSIS
    Office Open XML of Smart Intune Assessment & Design: package, XML text. Uses .NET only.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local

function ConvertTo-IadXmlText {
    <#
    .SYNOPSIS
        Escapes a text for XML and removes the characters that XML does not allow.
    #>
    [OutputType([string])]
    param([AllowNull()][AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $clean = [regex]::Replace($Text, '[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])', '')
    return [Security.SecurityElement]::Escape($clean)
}

function Save-IadPackage {
    <#
    .SYNOPSIS
        Writes the parts of an Office file through a temporary file.
    #>
    param([Parameter(Mandatory = $true)][Collections.IDictionary]$Parts, [Parameter(Mandatory = $true)][string]$Path)
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Path))
    $temporary = $Path + '.tmp'
    $stream = [IO.File]::Create($temporary)
    try {
        $zip = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($name in $Parts.Keys) {
                $writer = [IO.StreamWriter]::new($zip.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal).Open(), [Text.UTF8Encoding]::new($false))
                try { $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + [string]$Parts[$name]) } finally { $writer.Dispose() }
            }
        }
        finally { $zip.Dispose() }
    }
    finally { $stream.Dispose() }
    try { [IO.File]::Move($temporary, $Path, $true) }
    catch { [IO.File]::Delete($temporary); throw (New-IadException -Message "The file cannot be replaced: close it, then try again. $Path") }
}

function Get-IadCorePart {
    [OutputType([string])]
    param([string]$Title)
    $now = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ')
    return '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + (ConvertTo-IadXmlText $Title) + '</dc:title><dc:creator>Smart Intune Assessment &amp; Design</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:created></cp:coreProperties>'
}

Export-ModuleMember -Function 'ConvertTo-IadXmlText', 'Save-IadPackage', 'Get-IadCorePart'
