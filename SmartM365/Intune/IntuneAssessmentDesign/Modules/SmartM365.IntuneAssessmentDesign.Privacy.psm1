#Requires -Version 7.5
<#
.SYNOPSIS
    Privacy of Smart Intune Assessment & Design: signs of secrets, masking, removal of script contents.

.DESCRIPTION
    A secret is never returned, written or logged: only its form and its line number are kept.

.VERSION
    1.0.0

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
    # JSON in base64: site token of a security agent, for example. It starts with {" or {.
    EncodedToken     = '\b(?:eyJ|ewog|ewoJ|ew0K)[A-Za-z0-9+/_-]{20,}={0,2}'
}

$script:IadSecretHint = [regex]::new('PRIVATE KEY|SecureString|pass|pwd|secret|key|psk|[/-]p|sig=|bearer|eyJ|ewo|ew0K', 'IgnoreCase, CultureInvariant, Compiled')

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

# A command line that builds a credential, or holds a key or a connection text, is hidden whole.
$script:IadWholeCommand = '(?i)ConvertTo-SecureString|PSCredential|NetworkCredential|PRIVATE KEY-----|(?:AccountKey|SharedAccessKey)\s*=|[?&]sig=\S'
# A value: \"escaped\", "quoted", 'quoted', or up to the next space.
$script:IadCommandValue = '(?:\\"(?:(?!\\").)*(?:\\"|$)\S*|"(?:[^"]|"")*(?:"|$)\S*|''(?:[^'']|'''')*(?:''|$)\S*|[^\s"'']\S*)'
$script:IadCommandSecret = & {
    $value = $script:IadCommandValue
    # A value can start with - or / after = or :, but not after a space: that is the next option.
    $next = '["'']?(?:\s*[=:]\s*|\s+(?![-/]))'
    # Options of the net command, such as /user:"DOMAIN\a name". (?> ) never gives back a part of a name.
    $options = '(?>(?:/(?:"[^"]*"|[^\s"])+\s+)*)'
    $short = '(?:\w*(?<!by)pass|(?:\w*[_-])?(?:pw|pin|pincode)|\w*credentials?|\w*(?:activation|access|site|registration|enrol?lment|customer|security|auth|unlock|install)[_-]?code)'
    @(
        '(\w*(?:password|passwd|passphrase|passcode|pwd|secret|token|apikey|license|serial|key)\w*' + $next + ')' + $value
        # Short names are searched only as an option, or as a property followed by = or :.
        '((?:^|[\s"''])(?:--?|/)' + $short + $next + ')' + $value
        '((?:^|[\s"'';])(?:' + $short + '|code)\s*[=:]\s*)' + $value
        '((?:^|\s)(?:[-/]p|/rp)' + $next + ')' + $value
        '(\b7z\w*(?:\.exe)?["'']?\s(?:.*?\s)?-p)' + $value
        '((?:^|\s)(?:-u|--user|--proxy-user)(?:\s+|=)["'']?(?!\w:\\)[^\s:"'']+:(?!//))[^"''\s]+(?:[^"'']*(?=["'']))?'
        '(\b[a-z][a-z0-9+.-]*://[^\s:/@"'']*:)[^\s"'']+(?=@)'
        '(\bnet1?(?:\.exe)?["'']?\s+use\s+(?:["'']?(?:[a-z]\w*:|\*)["'']?\s+)?(?>\\?"\\\\[^"]*"|''\\\\[^'']*''|["'']?\\\\\S+)\s+' + $options + ')(?!/)' + $value
        '(\bnet1?(?:\.exe)?["'']?\s+user\s+(?>\\?"[^"]*"|''[^'']*''|\S+)\s+' + $options + ')(?!/)' + $value
    ) | ForEach-Object { [regex]::new($_, 'IgnoreCase, CultureInvariant') }
}

# Commands that give the name and the value in two options, in any order: reg add /v name /d value.
$script:IadNamedValue = & {
    # Up to the end of the command. A separator can belong to a password: escaped (^& in cmd, `; in PowerShell),
    # or with no space around it, because Intune runs a command without cmd. When in doubt the search goes on.
    $regPart = '(?:"[^"]*(?:"|$)|''[^'']*(?:''|$)|[`^].|(?!(?<=\s)[&|]|[&|](?:[&|]|\s+[^/\s]|\s*$))[^"''])*'
    $psPart = '(?:"(?:`.|[^"])*(?:"|$)|''[^'']*(?:''|$)|`.|(?!(?<=\s)[;&|]|[;&|](?:\s|$))[^"''])*'
    $secret = '["'']?[^\s"'']*(?:password|passwd|passphrase|passcode|pwd|secret|token|credential|license|serial|key\b|pass\b|pw\b|pin\b|psk\b)'
    $words = '(?:"[^"]*(?:password|passwd|passphrase|passcode|pwd|secret|token|credential|license|serial|key|pass|pw|pin|psk)\b[^"]*"|' + $secret + ')'
    # 0 and 1 are flags, not secrets: they describe a policy.
    $flag = '(?!["'']?(?:0x)?[01]["'']?(?:\s|$))'
    $value = $flag + $script:IadCommandValue
    $psValue = $flag + '(?:\\"(?:(?!\\").)*(?:\\"|$)\S*|"(?:`.|[^"]|"")*(?:"|$)\S*|''(?:[^'']|'''')*(?:''|$)\S*|[^\s"''](?:`.|\S)*)'
    @(
        , @(('\breg(?:\.exe)?["'']?\s+add\b' + $regPart), ('\s/v\s+' + $words + '|["'']?\S*(?:password|secret|token|key)["'']?\s(?:.*\s)?/ve\b'), ('(\s/d\s+)' + $value))
        , @(('\b(?:New|Set)-ItemProperty\b' + $psPart), ('\s-n(?:a(?:me?)?)?[\s:]+' + $words), ('(\s-va(?:l(?:ue?)?)?[\s:]+)' + $psValue))
    ) | ForEach-Object { [pscustomobject]@{ Command = [regex]::new($_[0], 'IgnoreCase, CultureInvariant'); Name = [regex]::new($_[1], 'IgnoreCase, CultureInvariant'); Value = [regex]::new($_[2], 'IgnoreCase, CultureInvariant') } }
}

function Protect-IadCommandLine {
    <#
    .SYNOPSIS
        Masks in a command line the value after a name such as password, token or key, after /p, and in
        user:password. A long mix of letters and digits is masked too, whatever the name of its option:
        it is the usual form of a token. Product codes (GUID), paths and file names stay.
    .DESCRIPTION
        The whole line is masked when it builds a credential: a part of it could keep the value.
        Usual forms only: a value given without any sign is not found.
    #>
    [OutputType([string])]
    param([AllowEmptyString()][string]$Text)
    if ($Text -match $script:IadWholeCommand) { return $script:IadMask }
    foreach ($form in $script:IadNamedValue) {
        foreach ($found in @($form.Command.Matches($Text) | Sort-Object Index -Descending)) {
            if ($form.Name.IsMatch($found.Value)) { $Text = $Text.Remove($found.Index, $found.Length).Insert($found.Index, $form.Value.Replace($found.Value, "`$1$script:IadMask")) }
        }
    }
    foreach ($pattern in $script:IadCommandSecret) { $Text = $pattern.Replace($Text, "`$1$script:IadMask") }
    $Text = [regex]::Replace($Text, $script:IadSecretPatterns.EncodedToken, $script:IadMask)
    return [regex]::Replace($Text, '(?<![\w.\\/%$+-])(?![0-9A-Fa-f]{8}(?:-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12})(?=[A-Za-z+/_=-]*[0-9])(?=[0-9+/_=-]*[A-Za-z])[A-Za-z0-9][A-Za-z0-9+/_-]{27,}={0,2}(?![\w.\\/:%+-])', $script:IadMask)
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

function Protect-IadStoredText {
    <#
    .SYNOPSIS
        Masks in place every text of the tenant kept in a saved assessment: names, descriptions, values,
        evidence, gaps, changes. Ids, hashes and technical paths stay as they are.
    #>
    param([AllowNull()]$InputObject)
    $stack = [Collections.Generic.Stack[object]]::new()
    $stack.Push(@($InputObject, $false))
    while ($stack.Count -gt 0) {
        $node, $isCommand = $stack.Pop()
        if ($null -eq $node -or $node -is [string] -or $node -is [ValueType]) { continue }
        if ($node -is [Collections.IList]) {
            for ($i = 0; $i -lt $node.Count; $i++) { if ($node[$i] -is [string]) { $node[$i] = Protect-IadStoredValue -Text $node[$i] -IsCommand $isCommand } else { $stack.Push(@($node[$i], $isCommand)) } }
            continue
        }
        # The path or the key of a row says that its values are command lines.
        foreach ($name in 'key', 'path') { if (@(Get-IadObjectPropertyOrDefault $node $name @()) -like '*CommandLine') { $isCommand = $true } }
        foreach ($property in @($node.PSObject.Properties)) {
            if ($property.Name -match '(?i)^(?:id|key|path|kind|sha256|evidenceHash|\w+Key|\w+Id)$') { continue }
            if ($property.Value -is [string]) { $property.Value = Protect-IadStoredValue -Text $property.Value -IsCommand $isCommand } else { $stack.Push(@($property.Value, $isCommand)) }
        }
    }
}

function Protect-IadStoredValue {
    [OutputType([string])]
    param([AllowEmptyString()][string]$Text, [bool]$IsCommand)
    if ($IsCommand) { $Text = Protect-IadCommandLine -Text $Text }
    return (Protect-IadText -Text $Text)
}

Export-ModuleMember -Function 'Protect-IadStoredText', 'Get-IadSecretIndicator', 'Protect-IadText', 'ConvertTo-IadContentSummary', 'Convert-IadPath', 'Protect-IadCommandLine', 'Remove-IadSecretValue'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBL74+PCXV4CPJO
# ocz9YkWnBfg/Cflu+JO9WtKuNeFDnKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIAb3NbgFoRXeKeUWpa1fLEDTgaAZs44Idyin7btOLU72MA0GCSqG
# SIb3DQEBAQUABIIBgBYGRtr8MfeyZDoe1DOfYTfi97DtXDeivarjPWSqRutSQhtV
# c3EoyFzOwyIXdSqeEyMFIAaPoucF8lB2y7eE8K5dQUAGT7gowCPxdD9NZnfZN2QA
# XCaABj2fcU4pYu/tuPCeTFOEOg3DbtAbvaKfyc4Xxz1fXvvPjo8avbhNbXYt6R/P
# JRHIqyaZO/wnJ8l/1mTpA29db3gSLL6MUx4Ae6Z3GThMkZsXj5ZcaSOZf18BG6Om
# lesckANIL4tvISUxjhmwU1VdIx0fm//K/r5Oz273a/734IEbt7KqEBJeVxiX7EAb
# jEWieYfB81fzM6traBV7536MZm+tJoTPvo/izXN13idocH2gqlMuDt0OKpSGfwZU
# O6udybw2oLaYfVhdtDl66DJJukQ8oDVp/6DoGAYDhumBuukfDCzrIJP9bw77mhRj
# 7Og8nBErw4VG4l8uVuG7omnjUFe1xpBqwnZmFJrKKV/hCG/LgQPXdUFQmcKrB5W5
# PDsTDBRitEHZjSw+rKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxOTI5
# MDBaMC8GCSqGSIb3DQEJBDEiBCBDPZ0wdFtQrox6eseJo+l7MKQD/ll7TEjV5LWy
# ehy+NTANBgkqhkiG9w0BAQEFAASCAgA8u1ZuHji4LY+nLp0FK+myPeygPV6yawN1
# mWCs/UZ9+6NAFTUMtEBiPob7Dj6WXySYistO1ieBb1yCdXi1AIpg8wZDyx9Ku4xG
# hX9/O+uZm28iGz27pw7q+5n1DDie19S6oF3OWuAqJzc2y7OZjGfs2wMyWTguh4In
# hibCwOfl8XFLvfl+9ygW3HWfZL6ScWZAw4gSv2B6Z6Uc5yMyVKTNsas0f52fHDZE
# JUaJl9mjMBmxlbdvrw7aD1uNEiEAlxcP2lgFVxJevG6MOM1H3BonbIqgIyS0Jgei
# QGqHlEjCrNmD4H+Tn6yGl1FoD2jX0YgjPHiYeO1/oNxhyewbOvQDujP5/fsG5jbL
# WeOktDjbpVQeXALvo8fHwl74AN0EOZiTA8/8BaIjTcr7NkvCZEz2SlGaozEIqpt4
# PaszyqCnDN9sZp68NyLFwp+J5N9O4k+JReCCADQEWdeurTNxWcc4lF6rRM9bpjyb
# oCrJBpVWdqk+FEjl90yKgB9TqpgPZIfoakrnL1M5gwvWYt+e1Sd4vxZ9D60/YMRr
# hoX/eNVSD74oiVtt+s+POGVg6s6fS7SekdcRlD5hN1bnXA7qy+bmCtWxMGwGL/5I
# w3ifZnTqdirk0lgRrBSwRTT5H0FEdfMZeMAMjRWf3lq5XCfWqlmWKEfmY0+TVFQa
# 2GjnzeSRDw==
# SIG # End signature block
