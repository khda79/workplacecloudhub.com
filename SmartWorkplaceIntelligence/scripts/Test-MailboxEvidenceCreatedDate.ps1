# Synthetic check of the 'Mailbox Created Date' column in MailboxEvidence.csv. No production data.
[CmdletBinding()]
param([string]$TestRoot = [IO.Path]::GetTempPath())
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$root = Join-Path ([IO.Path]::GetFullPath($TestRoot)) ('mailbox-created-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $root -Force | Out-Null
$script:checks = 0
function Check([bool]$Pass, [string]$Message) { if (-not $Pass) { throw "FAILED: $Message" }; $script:checks++ }
function New-Exo([string]$Name, [string]$Type, [string]$Iso, [string]$Display) {
    [pscustomobject][ordered]@{
        PrimarySmtpAddress = "$Name@example.com"; UserPrincipalName = "$Name@example.com"; DisplayName = $Name; MailboxType = $Type; RecipientTypeDetails = $Type
        AccountEnabled = 'True'; TotalItemSizeGB = '1.5'; ArchiveStatus = 'None'; SendAs = ''; FullAccess = ''; GrantSendOnBehalfTo = ''; LastUserActionTime = ''
        ForwardingSmtpAddress = ''; ForwardingAddress = ''; WhenMailboxCreatedIso8601 = $Iso; WhenMailboxCreated = $Display
    }
}
function Invoke-Case([string]$Name, [object[]]$Exo, [object[]]$OnPrem) {
    $data = Join-Path $root $Name
    New-Item -ItemType Directory -Path $data | Out-Null
    $Exo | Export-Csv (Join-Path $data 'Exchange_EXO_Mailboxes_AllDomains.csv') -NoTypeInformation
    [pscustomobject]@{PrimarySmtpAddress = 'none@example.com'; UserPrincipalName = 'none@example.com'; TotalItemSizeGB = ''; Archive_TotalItemSizeGB = ''; LastUserActionTime = '' } | Export-Csv (Join-Path $data 'Exchange_EXO_Mailboxes_AllDomains_Stats.csv') -NoTypeInformation
    [pscustomobject]@{PrimarySmtpAddress = 'none@example.com'; UserPrincipalName = 'none@example.com'; Archive_TotalItemSizeGB = '' } | Export-Csv (Join-Path $data 'Exchange_EXO_Mailboxes_AllDomains_Archive.csv') -NoTypeInformation
    [pscustomobject]@{PrimarySmtpAddress = 'none@example.com'; UserPrincipalName = 'none@example.com'; SendAs = ''; FullAccess = ''; GrantSendOnBehalfTo = '' } | Export-Csv (Join-Path $data 'Exchange_EXO_Mailboxes_AllDomains_Permissions.csv') -NoTypeInformation
    $OnPrem | Export-Csv (Join-Path $data 'Exchange_OnPrem_Mailboxes_AllDomains.csv') -NoTypeInformation
    [pscustomobject]@{Name = 'EX01'; AdminDisplayVersion = 'Version 15.2 (Build 2562.17)' } | Export-Csv (Join-Path $data 'Exchange_OnPrem_Servers_Inventory.csv') -NoTypeInformation -Delimiter ';'
    [pscustomobject]@{'User Principal Name' = 'user@example.com'; Country = 'France' } | Export-Csv (Join-Path $data 'users.csv') -NoTypeInformation
    & (Join-Path $PSScriptRoot 'New-MailboxEvidence.ps1') -DataRoot $data -UserEvidencePath (Join-Path $data 'users.csv') -OutputPath (Join-Path $data 'out/MailboxEvidence.csv') | Out-Null
    & (Join-Path $PSScriptRoot 'Test-PreparedEvidence.ps1') -Root (Join-Path $data 'out') -Tables 'Mailbox Evidence' -ReportPath (Join-Path $data 'validation.json') | Out-Null
    Check ((Get-Content -LiteralPath (Join-Path $data 'validation.json') -Raw | ConvertFrom-Json).Passed) "$Name matches the prepared contract"
    $index = @{}
    foreach ($row in (Import-Csv (Join-Path $data 'out/MailboxEvidence.csv'))) { $index[$row.'Primary SMTP Address'] = $row }
    return $index
}
try {
    $onPrem = [pscustomobject][ordered]@{
        PrimarySMTPaddress = 'local@example.com'; UserPrincipalName = 'local@example.com'; DisplayName = 'local'; ServerName = 'EX01'; 'TotalItemSize-In-MB' = '1024'; 'ArchiveTotalItemSize-In-MB' = ''
        ArchiveStatus = 'None'; SendAs = ''; FullAccess = ''; GrantSendOnBehalfTo = ''; LastLogonTime = ''; ForwardingSmtpAddress = ''; ForwardingAddress = ''
        IsShared = 'False'; IsResource = 'False'; RecipientType = 'UserMailbox'; AccountDisabled = 'False'; WhenMailboxCreatedIso8601 = '2026-07-28T16:00:20.0000000+02:00'; WhenMailboxCreated = '7/28/2026 4:00:20 PM'
    }
    $rows = Invoke-Case 'dates' @(
        (New-Exo 'user' 'UserMailbox' '2026-12-14T09:00:00.0000000+01:00' '12/14/2026 9:00:00 AM')
        (New-Exo 'midnight' 'UserMailbox' '2026-12-17T00:30:00.0000000+01:00' '12/17/2026 12:30:00 AM')
        (New-Exo 'zulu' 'UserMailbox' '2026-12-17T23:59:59Z' '')
        (New-Exo 'shared' 'SharedMailbox' '2024-02-29T10:00:00.0000000+01:00' '2/29/2024 10:00:00 AM')
        (New-Exo 'missing' 'UserMailbox' '' '05/10/2026 09:08:07')
        (New-Exo 'nooffset' 'UserMailbox' '2026-12-17T10:00:00' '')
        (New-Exo 'invalid' 'UserMailbox' '2026-13-45T10:00:00Z' '')
    ) @($onPrem)
    $expected = [ordered]@{user = '2026-12-14'; midnight = '2026-12-16'; zulu = '2026-12-17'; shared = '2024-02-29'; missing = ''; nooffset = ''; invalid = ''; local = '2026-07-28' }
    foreach ($name in $expected.Keys) { Check ($rows["$name@example.com"].'Mailbox Created Date' -ceq $expected[$name]) "Created date of $name" }
    Check ($rows['user@example.com'].Country -eq 'France' -and $rows['user@example.com'].'Evidence Status' -eq 'Observed') 'Existing columns are unchanged'
    $legacy = Invoke-Case 'legacy' @(New-Exo 'user' 'UserMailbox' '' '' | Select-Object * -ExcludeProperty WhenMailboxCreatedIso8601) @($onPrem | Select-Object * -ExcludeProperty WhenMailboxCreatedIso8601)
    Check ($legacy['user@example.com'].'Mailbox Created Date' -ceq '' -and $legacy['local@example.com'].'Mailbox Created Date' -ceq '') 'A source without the ISO column gives a blank date'
    Write-Output "PASS: $script:checks checks"
} finally {
    Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue
}
