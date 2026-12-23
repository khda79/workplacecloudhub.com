<#
.SYNOPSIS
End-to-end test of the WorkplaceCloudHub pre-push secret scan.

.DESCRIPTION
Builds a throwaway repository with a bare remote, installs the current pre-push hook with an inert
signing script, and checks real git push results. Every secret is synthetic and assembled at run
time, so this file contains no value that a scanner should report.
#>
[CmdletBinding()]
param([string]$RepoRoot)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
if (-not $RepoRoot) { $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot) }
$root = Join-Path ([IO.Path]::GetTempPath()) ('wch-secret-scan-' + [guid]::NewGuid().ToString('N'))
$work = Join-Path $root 'work'
$remote = Join-Path $root 'remote.git'
$utf8 = New-Object System.Text.UTF8Encoding($false)
$script:Count = 0

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw "FAILED: $Message" }
    $script:Count++
    Write-Host "PASS: $Message"
}
function Invoke-TestGit([string[]]$Arguments, [switch]$AllowFailure) {
    $previous = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try { $text = (& git -C $work @Arguments 2>&1 | ForEach-Object { [string]$_ }) -join "`n"; $code = $LASTEXITCODE }
    finally { $ErrorActionPreference = $previous }
    if ($code -ne 0 -and -not $AllowFailure) { throw "git $($Arguments -join ' ') failed: $text" }
    [pscustomobject]@{ Code = $code; Text = $text }
}
function Write-TestFile([string]$Path, [string[]]$Lines) {
    $full = Join-Path $work $Path
    $null = New-Item -ItemType Directory -Path (Split-Path -Parent $full) -Force
    [IO.File]::WriteAllText($full, (($Lines -join "`n") + "`n"), $utf8)
}
function Save-Commit([string]$Message) {
    $null = Invoke-TestGit @('add', '-A')
    $null = Invoke-TestGit @('commit', '-q', '-m', $Message)
}
function Push-Test([string]$Ref = 'main') { Invoke-TestGit @('push', '-q', 'origin', $Ref) -AllowFailure }
function Reset-Test { $null = Invoke-TestGit @('reset', '-q', '--hard', 'origin/main') }

$q = [string][char]39
$mix = 'aB3dE6gH9k' * 12
$hex = '0123456789abcdef' * 6
$rules = @(
    @('private key', ('-----BEGIN ' + 'RSA PRIVATE KEY-----')),
    @('AWS access key', ('id ' + 'AKIA' + 'ABCDEFGHIJ234567')),
    @('Google API key', ('AI' + 'za' + $mix.Substring(0, 35))),
    @('GitHub token', ('gh' + 'p_' + $mix.Substring(0, 36))),
    @('GitLab token', ('gl' + 'pat-' + $mix.Substring(0, 20))),
    @('Slack token', ('xo' + 'xb-' + $mix.Substring(0, 24))),
    @('AI provider key', ('s' + 'k-ant-' + $mix.Substring(0, 40))),
    @('package registry key', ('oy' + '2' + $hex.Substring(0, 43))),
    @('Entra client secret', ('abc8' + 'Q~' + $mix.Substring(0, 34))),
    @('JWT', ('ey' + 'J' + $mix.Substring(0, 20) + '.ey' + 'J' + $mix.Substring(0, 20) + '.' + $mix.Substring(0, 20))),
    @('Azure access key', ('Account' + 'Key=' + $mix.Substring(0, 86) + '==')),
    @('webhook URL', ('https://x.webhook.' + 'office.com/webhookb2/' + $mix.Substring(0, 40))),
    @('signed URL', ('https://x.logic.azure.com/w?sp=1&' + 'sig=' + $mix.Substring(0, 43))),
    @('serialized SecureString', ('01000000d08c9ddf' + '0115d1118c7a00c04fc297eb' + $hex.Substring(0, 40))),
    @('credentials in URL', ('https://admin:' + 'Hunter22Zed' + '@host.invalid/')),
    @('connection string password', ('Server=a;User Id=b;' + 'Pass' + 'word=Hunter22Zed;')),
    @('hardcoded SecureString', ('ConvertTo-' + 'SecureString ' + $q + 'Hunter22Zed' + $q + ' -AsPlainText')),
    @('hardcoded credential', ('$Client' + 'Secret = ' + $q + 'Hunter22Zed' + $q))
)

try {
    $null = New-Item -ItemType Directory -Path $work -Force
    & git init -q --bare $remote
    $null = Invoke-TestGit @('init', '-q')
    $null = Invoke-TestGit @('symbolic-ref', 'HEAD', 'refs/heads/main')
    foreach ($pair in @(@('user.name', 'Secret Scan Test'), @('user.email', 'secret-scan-test@example.invalid'), @('commit.gpgsign', 'false'), @('core.autocrlf', 'false'), @('core.hooksPath', '.githooks'))) {
        $null = Invoke-TestGit @('config', $pair[0], $pair[1])
    }
    $null = Invoke-TestGit @('remote', 'add', 'origin', $remote)
    $null = New-Item -ItemType Directory -Path (Join-Path $work '.githooks') -Force
    Copy-Item -LiteralPath (Join-Path $RepoRoot '.githooks\pre-push') -Destination (Join-Path $work '.githooks\pre-push')
    Write-TestFile 'Sign-WorkplaceCloudHubRepositoryPowerShellScripts.ps1' @('exit 0')
    Write-TestFile 'readme.txt' @('one', 'two', 'three')
    Save-Commit 'base'
    $r = Push-Test
    Assert-True ($r.Code -eq 0) "A clean first push is accepted. $($r.Text)"
    $null = Invoke-TestGit @('fetch', '-q', 'origin')

    # The refusal message lists at most 20 findings, so the rules are pushed in one commit of 18 lines.
    $lines = @('header') + @($rules | ForEach-Object { $_[1] })
    Write-TestFile 'my folder/rules file.txt' $lines
    Save-Commit 'rules'
    $r = Push-Test
    Assert-True ($r.Code -ne 0) 'A push that contains secrets is refused.'
    for ($i = 0; $i -lt $rules.Count; $i++) {
        $expected = 'my folder/rules file.txt:{0}  [{1}]' -f ($i + 2), $rules[$i][0]
        Assert-True ($r.Text.Contains($expected)) "Reported with file and line: $($rules[$i][0])"
    }
    foreach ($value in @('Hunter22Zed', $mix.Substring(0, 20), $hex.Substring(0, 20), 'ABCDEFGHIJ234567')) {
        Assert-True (-not $r.Text.Contains($value)) 'The refusal never prints the secret value.'
    }

    Write-TestFile 'my folder/rules file.txt' @('clean now')
    Save-Commit 'secret removed later'
    Assert-True ((Push-Test).Code -ne 0) 'A secret removed by a later commit is still refused.'
    Reset-Test

    Write-TestFile 'safe.ps1.txt' @(
        ('$Client' + 'Secret = ' + $q + '<your-secret-1>' + $q),
        ('$Pass' + 'word = ' + $q + 'synthetic-value-1' + $q),
        ('"PasswordLastSet": "2026-01-01T00:00:00Z"'),
        ('$secret = $env:MY_SECRET1; $Pass' + 'word = "$(Get-Value1)"'),
        ('$d.FindName(' + $q + 'Password' + $q + ').IsEnabled=$true;$d.FindName(' + $q + 'Next1' + $q + ')'),
        ('$ApiKey' + 'EnvironmentVariable = ' + $q + 'GALLERY_KEY_1' + $q),
        ('$Client' + 'Secret = ' + $q + 'Hunter22Zed' + $q + ' # secret-scan:allow')
    )
    Save-Commit 'placeholders'
    $r = Push-Test
    Assert-True ($r.Code -eq 0) "Placeholders, references and the reviewed marker are accepted. $($r.Text)"

    Write-TestFile 'note.txt' @('x')
    Save-Commit ('note ' + $rules[3][1])
    $r = Push-Test
    Assert-True ($r.Code -ne 0 -and $r.Text.Contains('(commit or tag message)  [GitHub token]')) 'A secret in a commit message is refused.'
    Reset-Test

    # A placeholder on the same line must not hide a real value, whichever comes first.
    $safe = 'synthetic-value'
    $masked = @(
        @('credentials in URL', ('https://admin:' + 'Hunter22Zed' + '@a.invalid/'), ('https://admin:' + $safe + '@b.invalid/')),
        @('connection string password', ('"Server=a;User Id=b;' + 'Pass' + 'word=Hunter22Zed;"'), ('"Server=a;User Id=b;' + 'Pass' + 'word=' + $safe + ';"')),
        @('hardcoded SecureString', ('ConvertTo-' + 'SecureString ' + $q + 'Hunter Zed' + $q), ('ConvertTo-' + 'SecureString ' + $q + $safe + $q))
    )
    $lines = @($masked | ForEach-Object { ($_[1] + ' ' + $_[2]); ($_[2] + ' ' + $_[1]) })
    Write-TestFile 'masked.txt' $lines
    Save-Commit 'masked'
    $r = Push-Test
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $expected = 'masked.txt:{0}  [{1}]' -f ($i + 1), $masked[[int][Math]::Floor($i / 2)][0]
        Assert-True ($r.Code -ne 0 -and $r.Text.Contains($expected)) "A placeholder does not hide a real value: line $($i + 1), $($masked[[int][Math]::Floor($i / 2)][0])"
    }
    Reset-Test

    foreach ($encoding in @([Text.Encoding]::Unicode, [Text.Encoding]::BigEndianUnicode)) {
        $content = "first`r`n" + $rules[17][1] + "`r`n"
        [IO.File]::WriteAllBytes((Join-Path $work 'wide.txt'), [byte[]]($encoding.GetPreamble() + $encoding.GetBytes($content)))
        Save-Commit 'wide'
        $r = Push-Test
        Assert-True ($r.Code -ne 0 -and $r.Text.Contains('wide.txt:2  [hardcoded credential]')) "A secret in a $($encoding.WebName) file is refused."
        Reset-Test
    }
    [IO.File]::WriteAllBytes((Join-Path $work 'data.bin'), [byte[]](@(0, 1, 2, 0, 10) + [Text.Encoding]::ASCII.GetBytes($rules[3][1]) + @(0, 255)))
    Save-Commit 'binary'
    $r = Push-Test
    Assert-True ($r.Code -ne 0 -and $r.Text.Contains('data.bin:2  [GitHub token]')) 'A secret in a binary file is refused.'
    Reset-Test

    $null = Invoke-TestGit @('tag', '-a', 'clean-tag', '-m', 'clean')
    $r = Push-Test 'clean-tag'
    Assert-True ($r.Code -eq 0) "A clean annotated tag is accepted. $($r.Text)"
    $null = Invoke-TestGit @('tag', '-a', 'inner-tag', '-m', ('note ' + $rules[3][1]))
    $r = Push-Test 'inner-tag'
    Assert-True ($r.Code -ne 0 -and $r.Text.Contains('(commit or tag message)  [GitHub token]')) 'A secret in an annotated tag message is refused.'
    $null = Invoke-TestGit @('tag', '-a', 'outer-tag', '-m', 'clean', 'inner-tag')
    Assert-True ((Push-Test 'outer-tag').Code -ne 0) 'A secret in a nested tag message is refused.'

    Write-TestFile 'certs/client.PFX' @('binary')
    Save-Commit 'key store'
    $r = Push-Test
    Assert-True ($r.Code -ne 0 -and $r.Text.Contains('certs/client.PFX:0  [key store file]')) 'A key store file is refused by name.'
    Reset-Test

    $null = Invoke-TestGit @('checkout', '-q', '-b', 'side')
    Write-TestFile 'side.txt' @('side')
    Save-Commit 'side'
    $null = Invoke-TestGit @('checkout', '-q', 'main')
    Write-TestFile 'main.txt' @('main')
    Save-Commit 'main'
    $null = Invoke-TestGit @('merge', '-q', '--no-ff', '--no-commit', 'side')
    Write-TestFile 'side.txt' @('side', $rules[17][1])
    Save-Commit 'merge'
    $r = Push-Test
    Assert-True ($r.Code -ne 0 -and $r.Text.Contains('side.txt:2  [hardcoded credential]')) 'A secret added only in a merge commit is refused.'
    Reset-Test

    # Combined merge diffs do not show binary content, even with --text.
    $null = Invoke-TestGit @('checkout', '-q', '-b', 'side-wide')
    [IO.File]::WriteAllBytes((Join-Path $work 'my wide.txt'), [Text.Encoding]::Unicode.GetBytes("side`r`n"))
    Save-Commit 'side wide'
    $null = Invoke-TestGit @('checkout', '-q', 'main')
    [IO.File]::WriteAllBytes((Join-Path $work 'my wide.txt'), [Text.Encoding]::Unicode.GetBytes("main`r`n"))
    Save-Commit 'main wide'
    foreach ($case in @(@('clean', 'nothing'), @('secret', $rules[17][1]))) {
        $null = Invoke-TestGit @('merge', '-q', '--no-ff', '--no-commit', 'side-wide') -AllowFailure
        [IO.File]::WriteAllBytes((Join-Path $work 'my wide.txt'), [Text.Encoding]::Unicode.GetBytes("merged`r`n" + $case[1] + "`r`n"))
        Save-Commit 'merge wide'
        if ($case[0] -eq 'secret') {
            $r = Push-Test
            Assert-True ($r.Code -ne 0 -and $r.Text.Contains('my wide.txt:2  [hardcoded credential]')) 'A UTF-16 secret added only in a merge commit is refused.'
        }
        else {
            $r = Invoke-TestGit @('push', '-q', 'origin', 'main:refs/heads/clean-merge') -AllowFailure
            Assert-True ($r.Code -eq 0) "A clean merge of UTF-16 files is accepted. $($r.Text)"
            $null = Invoke-TestGit @('reset', '-q', '--hard', 'HEAD^1')
        }
    }
    Reset-Test

    # Only refs that lead to a commit can be scanned, so any other object is refused.
    foreach ($target in @('HEAD:readme.txt', 'HEAD^{tree}')) {
        $name = if ($target -like '*tree*') { 'tree' } else { 'blob' }
        $null = Invoke-TestGit @('tag', "light-$name", $target)
        $null = Invoke-TestGit @('tag', '-a', "full-$name", '-m', 'clean', $target)
        foreach ($tag in @("light-$name", "full-$name")) {
            $r = Push-Test $tag
            Assert-True ($r.Code -ne 0 -and $r.Text.Contains('secret scan failed; push refused')) "A tag that points to a $name is refused: $tag"
        }
    }

    $null = Invoke-TestGit @('checkout', '-q', '-b', 'topic')
    Write-TestFile 'topic.txt' @($rules[0][1])
    Save-Commit 'topic'
    Assert-True ((Push-Test 'topic').Code -ne 0) 'A secret on a new branch is refused.'
    $null = Invoke-TestGit @('push', '-q', '--no-verify', 'origin', 'topic')
    Write-TestFile 'topic.txt' @('clean')
    Save-Commit 'cleanup'
    $r = Push-Test 'topic'
    Assert-True ($r.Code -eq 0) "Removing an already pushed secret is accepted. $($r.Text)"

    $null = Invoke-TestGit @('checkout', '-q', 'main')
    Write-TestFile 'last.txt' @('clean')
    Save-Commit 'last'
    # A failing awk must refuse the push. The stub replaces the command name in this throwaway hook only.
    $hook = Join-Path $work '.githooks\pre-push'
    $original = [IO.File]::ReadAllText($hook)
    [IO.File]::WriteAllText($hook, $original.Replace('LC_ALL=C awk ', 'LC_ALL=C missing-awk-command '), $utf8)
    $r = Push-Test
    Assert-True ($r.Code -ne 0 -and $r.Text.Contains('secret scan failed; push refused')) 'A scan error refuses the push.'
    [IO.File]::WriteAllText($hook, $original, $utf8)
    Assert-True ((Push-Test).Code -eq 0) 'The same clean commit is accepted once the scan works.'
    Write-Host "All pre-push secret scan assertions passed ($script:Count)."
}
finally {
    if (Test-Path -LiteralPath $root) { Remove-Item -LiteralPath $root -Recurse -Force -Confirm:$false }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB/QPnMNiuzmSL2
# ePlfPk1efCzOTQkFLqfWouzP+0Mi8aCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIMtwa6agOM3HcTOpPEHU2YyegcB3xi0zttBO4JBH2z5aMA0GCSqG
# SIb3DQEBAQUABIIBgGByH8E56odBRMT5pWhd/n2us+SIyyvJOjPtbk+UGhsg3xCz
# BfbrYWoYqrbyWV+CVGrEIfh9ib7Iqx1q+eSX+1fgr7J+Y3QGsXnn6BJqNdH3/PZt
# v9FAne0S/9tFFY5ovq4XEp0icHhn46BvrKj1mLCapa8d6vreACBJY4aqiVGemte9
# FoXmyIPUAP4I5gRYm5rUq+zRRCWjhLdCOY6v/y2gPab7LlWsEHX+4X20NAcFfICU
# rJeqbkg1FbfHxPtWSWF8QxO0UQ7mIkDAeTsUb+sUWggkgLS3aoRbkuYpKezWU6wr
# 0sYfgFd0heN2XtzBL+dPdOw04BYDTok4OmAKvq1JGBVUMwkLjiCM+hOi/+wdSyQr
# Yd0ztvrXxP9O66Wu2jcSupu6KJ5A4u+gCTMSTQPX/7Q876kwuWxExvVxX7wW2APK
# V1CjelBwkmFTW1u2fekrxybY12PkDUGeItGsh4o9THcZgfJSaI0rqG87+ahiGTC6
# mBiNaEAOQj2uggXGlaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjMyMzI0
# MjlaMC8GCSqGSIb3DQEJBDEiBCDvUsSFxGCJHfMwNXhGfMtdf57utT5eG7P2sPnA
# b5yn1TANBgkqhkiG9w0BAQEFAASCAgAJgKhJ58gE0PkTixGjloycWLrg3HVtO1bK
# BZwWqJfjAlC3U9IuIQjO8tUb4zKM901tHSD3N+5wj3N2Ao4p2WuI5KqH1v12/0W7
# R/PjQoLoBrO3E00jUcT9dzpv+KZ5EoS/rFC3ArJ13rf0e3cGFtDNi3iicRcS77wA
# HEIEaigBAhOJTaXWjsyfqtQFZr7piW8l9YV8g6ZR4pmUQVK3cwwtqih8Xh/hMuUE
# TAqMO97L/saNZyfppUTUTuZ8tbeLNLrsUuK+B+GSKduRcnJaYNWRemvA3zy894uA
# dvVY93yF8j9DYjUOiJL5n04TAtSOwoRX1fVhJqQp9fhzefv3E3If1E+1h7WcpV6D
# XXmrZuSntJek5PlNSHprKjk0SPlekw9urGenIR7Kw8h0KKtdRdmT37wvBpO9tKCP
# oB8ENTjMBD1mrt3wm+tC36lUL0wWmRmLpbTMIvK1ySTrMJdmnI6Sj1H7OmFyVnQn
# bkcfml+4CcODCf2M31sDO1BdJt8KUQ/wvfmZpZRoegnIPMNCkbOd/kkjXGhZOrjP
# ar1dqx/wCaGHAlYUkKJ2Hqfz/DxjoEqNL+gUPfng/+DkPKT2YTOJ7nW9I1BuN4jT
# 8FSXbtu2GvOCjyapsy4tzl9LTmv+qmVQXqE7QqaOnDIOQwemNIysJU9Y9363kcz/
# yQP3djnr5Q==
# SIG # End signature block
