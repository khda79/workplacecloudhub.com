#Requires -Version 7.5
<#
.SYNOPSIS
    Privacy of Smart Intune Assessment & Design: signs of secrets, masking, removal of script contents.

.DESCRIPTION
    A secret is never returned, written or logged: only its form and its line number are kept.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local

$script:IadMask = '[masked]'

# Usual forms only. A script without a sign can still hold a secret.
$script:IadSecretPatterns = [ordered]@{
    PrivateKey       = '-----BEGIN [A-Z ]*PRIVATE KEY-----'
    PlainSecureText  = '(?i)ConvertTo-SecureString\b.*(?:-AsPlainText|\s-a[a-z]*\b)'
    NamedSecret      = '(?i)(?:password|passwd|pwd|passphrase|secret|api[_-]?key|access[_-]?key|shared[_-]?key|psk)\w*["'']?\s*(?:=|:)\s*["''](?!\s*["''])[^"''$][^"'']{2,}["'']'
    CommandPassword  = '(?i)(?:\s|/)(?:-{0,2}password|/p|-p)[:=\s]\s*["''](?!\$)[^"'']{4,}["'']'
    ConnectionString = '(?i)(?:AccountKey|SharedAccessKey|Password|Pwd)\s*=\s*[^;"''\s$]{4,}\s*;'
    SharedSignature  = '(?i)[?&]sig=[A-Za-z0-9%+/=]{16,}'
    BearerToken      = '(?i)bearer\s+[A-Za-z0-9._~+/-]{20,}|\beyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}'
}

$script:IadSecretHint = [regex]::new('PRIVATE KEY|SecureString|pass|pwd|secret|key|psk|[/-]p|sig=|bearer|eyJ', 'IgnoreCase, CultureInvariant, Compiled')

function Get-IadSecretIndicator {
    <#
    .SYNOPSIS
        Returns the form and the line of each usual sign of a secret. Never the text itself.
    #>
    [CmdletBinding()]
    param([AllowNull()][AllowEmptyString()][string]$Text)
    $found = [Collections.Generic.List[object]]::new()
    $number = 0
    foreach ($line in ([string]$Text -split "`r?`n")) {
        $number++
        foreach ($name in $script:IadSecretPatterns.Keys) {
            if ($line -match $script:IadSecretPatterns[$name]) { $found.Add([pscustomobject]@{ form = $name; line = $number }) }
        }
    }
    return , $found.ToArray()
}

function Protect-IadText {
    <#
    .SYNOPSIS
        Returns the text, or a mask when it has a usual form of secret.
    #>
    [OutputType([string])]
    param([AllowNull()][AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    # Quick test first: every form holds one of these words.
    if (-not $script:IadSecretHint.IsMatch($Text)) { return $Text }
    if ((Get-IadSecretIndicator -Text $Text).Count -gt 0) { return $script:IadMask }
    return $Text
}

function ConvertTo-IadContentSummary {
    <#
    .SYNOPSIS
        Replaces a base64 content by its size, its hash and the signs of secrets found in it.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Base64)
    # Graph gives most contents in base64; the others are measured as they are.
    $bytes = try { [Convert]::FromBase64String($Base64) } catch { [Text.Encoding]::UTF8.GetBytes($Base64) }
    try {
        $reader = [IO.StreamReader]::new([IO.MemoryStream]::new($bytes), [Text.Encoding]::UTF8, $true)
        return [pscustomobject]@{
            size       = $bytes.Length
            sha256     = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
            indicators = (Get-IadSecretIndicator -Text $reader.ReadToEnd())
        }
    }
    finally { [Array]::Clear($bytes) }
}

$script:SecretName = '(?i)(?:password|passphrase|secret|presharedkey|privatekey|productkey|exitcode|pincode)$|^(?:token|tokenValue|enrollmentTokenValue|qrCodeContent|qrCodeImage|certificateSerialNumber|companyCodes|license|pfxBlob\w*)$'

function Protect-IadCommandLine {
    <#
    .SYNOPSIS
        Masks in a command line the value after a name such as password, token or key, and after /p.
    #>
    [OutputType([string])]
    param([AllowEmptyString()][string]$Text)
    $value = '("[^"]*"|''[^'']*''|[^\s"'']\S*)'
    $Text = [regex]::Replace($Text, '(?i)(\w*(?:password|passwd|passphrase|pwd|secret|token|apikey|license|serial|key)\w*["'']?(?:\s*[=:]\s*|\s+))(?![-/])' + $value, "`$1$script:IadMask")
    return [regex]::Replace($Text, '(?i)((?:^|\s)[-/]p(?:\s*[=:]\s*|\s+))(?![-/])' + $value, "`$1$script:IadMask")
}

function Convert-IadPath {
    <#
    .SYNOPSIS
        Replaces in place each value found at a path such as 'rules[].scriptContent' by the answer of a
        script block; $null removes the property.
    #>
    param([AllowNull()]$InputObject, [Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][scriptblock]$Action)
    $parts = $Path -split '\.', 2
    $name = $parts[0] -replace '\[\]$', ''
    foreach ($node in @($InputObject)) {
        if ($null -eq $node -or $node -is [string] -or $node -is [ValueType]) { continue }
        $property = $node.PSObject.Properties[$name]
        if ($null -eq $property -or $null -eq $property.Value) { continue }
        if ($parts.Count -gt 1) { Convert-IadPath -InputObject $property.Value -Path $parts[1] -Action $Action; continue }
        $new = & $Action $property.Value
        if ($null -eq $new) { $node.PSObject.Properties.Remove($name) } else { $property.Value = $new }
    }
}

function Remove-IadSecretValue {
    <#
    .SYNOPSIS
        Removes in place the values that Microsoft Graph marks as secret, the properties that always
        hold one, and any text with a usual form of secret, before anything is written.
    #>
    param([AllowNull()]$InputObject)
    $stack = [Collections.Generic.Stack[object]]::new()
    if ($null -ne $InputObject) { $stack.Push($InputObject) }
    while ($stack.Count -gt 0) {
        $node = $stack.Pop()
        if ($null -eq $node -or $node -is [string] -or $node -is [ValueType]) { continue }
        if ($node -is [Collections.IEnumerable]) { foreach ($child in $node) { if ($null -ne $child) { $stack.Push($child) } }; continue }
        $type = Get-IadPropertyText -InputObject $node -Path '@odata.type'
        foreach ($property in @($node.PSObject.Properties)) {
            # Any shape of value is masked, except a flag, a number or nothing: they describe a policy.
            $holds = $null -ne $property.Value -and $property.Value -isnot [ValueType]
            if ($holds -and (($type -like '*SecretSettingValue' -and $property.Name -eq 'value') -or $property.Name -match $script:SecretName)) { $property.Value = $script:IadMask; continue }
            if ($property.Name -like '*CommandLine' -and $property.Value -is [string]) { $property.Value = Protect-IadText -Text (Protect-IadCommandLine -Text $property.Value); continue }
            if ($property.Value -is [string]) { if ($property.Name -notmatch '(?i)^(?:id|@odata\.\w+|\w+Id)$') { $property.Value = Protect-IadText -Text $property.Value }; continue }
            if ($property.Value -is [Collections.IList]) { for ($i = 0; $i -lt $property.Value.Count; $i++) { if ($property.Value[$i] -is [string]) { $property.Value[$i] = Protect-IadText -Text $property.Value[$i] } } }
            $stack.Push($property.Value)
        }
    }
}

Export-ModuleMember -Function 'Get-IadSecretIndicator', 'Protect-IadText', 'ConvertTo-IadContentSummary', 'Convert-IadPath', 'Protect-IadCommandLine', 'Remove-IadSecretValue'
