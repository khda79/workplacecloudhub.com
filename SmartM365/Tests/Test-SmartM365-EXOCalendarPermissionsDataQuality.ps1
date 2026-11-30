<#
.SYNOPSIS
Synthetic, offline data-quality tests for the Exchange Online calendar-permission collector.
.VERSION
1.2.0
#>
[CmdletBinding()]
param(
    [string]$SourceRoot,
    [string]$ResultPath
)

$ErrorActionPreference = 'Stop'
if (-not $SourceRoot) { $SourceRoot = Split-Path $PSScriptRoot -Parent }
$results = [System.Collections.Generic.List[object]]::new()

function Assert-Offline {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw $Message }
}

function Test-OfflineCase {
    param([string]$Name, [scriptblock]$Body)
    try {
        & $Body
        [void]$results.Add([pscustomobject]@{ Name=$Name; Passed=$true; Error='' })
    }
    catch {
        [void]$results.Add([pscustomobject]@{ Name=$Name; Passed=$false; Error=$_.Exception.Message })
    }
}

function Get-FunctionText {
    param([string]$Path, [string[]]$Names)
    $tokens=$null; $parseErrors=$null
    $ast=[Management.Automation.Language.Parser]::ParseFile($Path,[ref]$tokens,[ref]$parseErrors)
    if($parseErrors.Count){throw "Source parse failed: $Path"}
    foreach($name in $Names){
        $node=$ast.Find({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name},$true)
        if($null -eq $node){throw "Function not found: $name"}
        $node.Extent.Text
    }
}

$collectorPath = Join-Path $SourceRoot 'SmartInventory/ExchangeInventory/CalendarPermissions/SmartM365-EXO-Mailboxes-CalPerm_Inventory.ps1'
$functionNames = @(
    'Get-CalendarPermissionPropertyValue',
    'ConvertTo-CalendarPermissionKeyComponent',
    'New-CalendarPermissionRow',
    'New-CalendarStatusRow',
    'Get-MailboxCoverageKey',
    'Resolve-CalendarMailboxAddressConflicts',
    'Resolve-CalendarPermissionExportRows',
    'Assert-CalendarPermissionCoverage',
    'Export-CalendarPermissionRows',
    'Get-WorkerPermissionPropertyValue',
    'ConvertTo-WorkerPermissionKeyComponent',
    'New-WorkerCalendarPermissionRow',
    'New-WorkerCalendarStatusRow'
)
$module = New-Module -ScriptBlock ([scriptblock]::Create((@(Get-FunctionText -Path $collectorPath -Names $functionNames) -join "`n")))

try {
    Test-OfflineCase 'CSV publication accepts status rows and rejects incomplete evidence before writing' {
        $corePath = Join-Path $SourceRoot 'Modules/SmartM365.Core/SmartM365.Core.psm1'
        $names = @('Initialize-SmartM365DefaultCsvValidationRules','Add-SmartM365CsvValidationRule',
            'Get-SmartM365CsvValidationRule','Get-SmartM365CsvValidationBaseName','Assert-SmartM365CsvDataCompleteness')
        $rules = [scriptblock]::Create((@(Get-FunctionText -Path $corePath -Names $names) -join "`n"))
        & $module {
            param($Rules)
            . $Rules
            function WriteLog { param($Message,$Level) }
            function ExportAndCopyCsv {
                param($BaseFileName,$OutputPath,$GlobalPath,$Data,$Encoding,[switch]$NoTypeInformation,[switch]$NoMaxItemsRowLimit)
                # Both gates used by Core: before export and again before serializing the timestamped CSV.
                Assert-SmartM365CsvDataCompleteness -Data $Data -BaseFileName $BaseFileName
                Assert-SmartM365CsvDataCompleteness -Data $Data -TimestampedPath ("${BaseFileName}_20261127_132807.csv")
                $Data
            }
            $oldRules = $global:SmartM365CsvValidationRules
            try {
                $global:SmartM365CsvValidationRules = @{}
                Initialize-SmartM365DefaultCsvValidationRules
                $base = 'Exchange_EXO_MailboxCalendarPermissions_AllDomains'
                $original = $global:SmartM365CsvValidationRules[$base]
                $rows = @(
                    foreach ($i in 1..188) {
                        New-CalendarStatusRow -Mailbox "mailbox$i@example.test" -UPN "mailbox$i@example.test" -Status NoCalendarFolder -Message 'Calendar not found.'
                    }
                    New-CalendarStatusRow -Mailbox 'empty@example.test' -UPN 'empty@example.test' -CalendarFolder Calendar -Status NoExplicitPermissions -UseLegacyNoPermissionPlaceholder $false
                    New-CalendarPermissionRow -Mailbox 'owner@example.test' -UPN 'owner@example.test' -CalendarFolder Calendar -Permission ([pscustomobject]@{User='Delegate';AccessRights=@('Reviewer')})
                )
                $arguments = @{OutputPath='history';GlobalPath='latest'}
                $published = @(Export-CalendarPermissionRows -Rows $rows @arguments)
                if ($published.Count -ne 190 -or $published[0].User -ne '' -or $published[188].AccessRights -ne '' -or $published[189].AccessRights -ne 'Reviewer') {
                    throw 'Valid status or permission evidence was dropped or rewritten.'
                }
                foreach ($case in @(
                    @{Index=189;Field='User';Error='Collected calendar permission row is incomplete'},
                    @{Index=189;Field='AccessRights';Error='Collected calendar permission row is incomplete'},
                    @{Index=0;Field='Mailbox';Error='without a mailbox identity'},
                    @{Index=0;Field='CollectionMessage';Error='no diagnostic message'},
                    @{Index=188;Field='CalendarFolder';Error='has no calendar folder'}
                )) {
                    $invalid = $rows[$case.Index].PSObject.Copy()
                    $invalid.($case.Field) = ' '
                    $message = ''
                    try { Export-CalendarPermissionRows -Rows ($rows + $invalid) @arguments | Out-Null }
                    catch { $message = $_.Exception.Message }
                    if ($message -notmatch $case.Error) { throw "Unexpected result for $($case.Field): $message" }
                }
                # A failing Core gate must also restore the original shared rule.
                $original.ExpectedRowCount = 191
                $message = ''
                try { Export-CalendarPermissionRows -Rows $rows @arguments | Out-Null }
                catch { $message = $_.Exception.Message }
                if ($message -notmatch 'row count mismatch' -or
                    -not [object]::ReferenceEquals($original,$global:SmartM365CsvValidationRules[$base]) -or
                    $original.CriticalFields -notcontains 'AccessRights') { throw 'The export lost or leaked a Core rule.' }
            }
            finally { $global:SmartM365CsvValidationRules = $oldRules }
        } $rules
    }

    Test-OfflineCase 'Stable principal identity is exported and exact stable-key duplicates are removed' {
        $observed = & $module {
            $principal = [pscustomobject]@{
                ADRecipient = [pscustomobject]@{
                    ExternalDirectoryObjectId = '00000000-0000-0000-0000-000000000123'
                    PrimarySmtpAddress = 'delegate@example.test'
                    RecipientTypeDetails = 'UserMailbox'
                }
            }
            $permission = [pscustomobject]@{ User=$principal; AccessRights=@('Reviewer','Editor','Reviewer') }
            $row = New-CalendarPermissionRow -Mailbox 'owner@example.test' -UPN 'owner@example.test' -CalendarFolder 'Calendar' -Permission $permission
            $resolved = Resolve-CalendarPermissionExportRows -Rows @($row,$row)
            [pscustomobject]@{ Row=$row; Resolved=$resolved }
        }
        Assert-Offline ($observed.Row.PermissionPrincipalId -ceq '00000000-0000-0000-0000-000000000123') 'Stable Exchange principal ID was not exported.'
        Assert-Offline ($observed.Row.PermissionPrincipalSmtpAddress -ceq 'delegate@example.test') 'Principal SMTP address was not exported.'
        Assert-Offline ($observed.Row.PermissionKeySource -ceq 'StableId') 'Stable ID was not preferred for the permission key.'
        Assert-Offline ($observed.Row.AccessRights -ceq 'Editor,Reviewer') 'Access rights were not normalized deterministically.'
        Assert-Offline ($observed.Resolved.Rows.Count -eq 1 -and $observed.Resolved.DeduplicatedStableRowCount -eq 1) 'Exact stable-key duplicate was not removed exactly once.'
        Assert-Offline ($observed.Resolved.Diagnostics.Count -eq 0) 'Stable-key duplicate was incorrectly reported as ambiguous.'
    }

    Test-OfflineCase 'Display-name-only collisions are preserved and explicitly diagnosed' {
        $observed = & $module {
            $firstPermission = [pscustomobject]@{ User='Same Display Name'; AccessRights=@('Reviewer') }
            $secondPermission = [pscustomobject]@{ User='Same Display Name'; AccessRights=@('Editor') }
            $first = New-CalendarPermissionRow -Mailbox 'owner@example.test' -UPN 'owner@example.test' -CalendarFolder 'Calendar' -Permission $firstPermission
            $second = New-CalendarPermissionRow -Mailbox 'owner@example.test' -UPN 'owner@example.test' -CalendarFolder 'Calendar' -Permission $secondPermission
            Resolve-CalendarPermissionExportRows -Rows @($first,$second)
        }
        Assert-Offline ($observed.Rows.Count -eq 2) 'Ambiguous rows were silently deduplicated.'
        Assert-Offline (@($observed.Rows | Where-Object CollectionStatus -eq 'AmbiguousPrincipalCollision').Count -eq 2) 'Ambiguous rows were not explicitly marked.'
        Assert-Offline ($observed.Diagnostics.Count -eq 2 -and $observed.AmbiguousPermissionKeyCount -eq 1) 'Ambiguous collision diagnostic is incomplete.'
    }

    Test-OfflineCase 'Parallel worker rows retain the same schema and stable-key semantics' {
        $observed = & $module {
            $principal = [pscustomobject]@{
                ADRecipient = [pscustomobject]@{
                    ExternalDirectoryObjectId = '00000000-0000-0000-0000-000000000456'
                    PrimarySmtpAddress = 'parallel@example.test'
                    RecipientTypeDetails = 'UserMailbox'
                }
            }
            $permission = [pscustomobject]@{User=$principal;AccessRights=@('Reviewer')}
            $parent = New-CalendarPermissionRow -Mailbox 'owner@example.test' -UPN 'owner@example.test' -CalendarFolder 'Calendar' -Permission $permission
            $worker = New-WorkerCalendarPermissionRow -Mailbox 'owner@example.test' -UPN 'owner@example.test' -CalendarFolder 'Calendar' -Permission $permission
            $workerMissing = New-WorkerCalendarStatusRow -Mailbox 'missing@example.test' -UPN 'missing@example.test' -CalendarFolder '' `
                -Status 'NoCalendarFolder' -Message 'Synthetic.' -UseLegacyPlaceholder $false
            [pscustomobject]@{Parent=$parent;Worker=$worker;WorkerMissing=$workerMissing}
        }
        Assert-Offline ((@($observed.Parent.PSObject.Properties.Name) -join '|') -ceq (@($observed.Worker.PSObject.Properties.Name) -join '|')) 'Parallel and sequential permission schemas diverge.'
        Assert-Offline ($observed.Parent.PermissionKey -ceq $observed.Worker.PermissionKey -and $observed.Worker.PermissionKeySource -ceq 'StableId') 'Parallel worker builds a different stable permission key.'
        Assert-Offline ($observed.WorkerMissing.CollectionStatus -ceq 'NoCalendarFolder' -and -not $observed.WorkerMissing.User) 'Parallel worker does not represent a missing calendar honestly.'
    }

    Test-OfflineCase 'Missing calendar folder remains an explicit mailbox coverage row' {
        $row = & $module {
            New-CalendarStatusRow -Mailbox 'missing@example.test' -UPN 'missing@example.test' -Status 'NoCalendarFolder' -Message 'Synthetic missing calendar.'
        }
        Assert-Offline ($row.CollectionStatus -ceq 'NoCalendarFolder') 'Missing calendar status was not exported.'
        Assert-Offline ($row.CollectionMessage -ceq 'Synthetic missing calendar.') 'Missing calendar diagnostic message was lost.'
        Assert-Offline ([string]::IsNullOrWhiteSpace($row.User) -and [string]::IsNullOrWhiteSpace($row.AccessRights)) 'Unavailable permission fields were presented as measured.'
    }

    Test-OfflineCase 'Coverage accepts main or structured error evidence and refuses silent loss' {
        $observed = & $module {
            $mailboxes = @(
                [pscustomobject]@{PrimarySmtpAddress='one@example.test';UserPrincipalName='one@example.test'},
                [pscustomobject]@{PrimarySmtpAddress='two@example.test';UserPrincipalName='two@example.test'}
            )
            $mainRow = New-CalendarStatusRow -Mailbox 'one@example.test' -UPN 'one@example.test' -Status 'NoCalendarFolder' -Message 'Synthetic.'
            $errorRow = [pscustomobject]@{Mailbox='two@example.test';UPN='two@example.test'}
            $accepted = Assert-CalendarPermissionCoverage -Mailboxes $mailboxes -ExportRows @($mainRow) -ErrorRows @($errorRow) -ProcessedCount 2
            $refused = $false
            try {
                Assert-CalendarPermissionCoverage -Mailboxes $mailboxes -ExportRows @($mainRow) -ErrorRows @() -ProcessedCount 2 | Out-Null
            }
            catch { $refused = $true }
            [pscustomobject]@{Accepted=$accepted;Refused=$refused}
        }
        Assert-Offline ($observed.Accepted.ExpectedCount -eq 2 -and $observed.Accepted.RepresentedCount -eq 2) 'Main/error union did not satisfy coverage.'
        Assert-Offline $observed.Refused 'Coverage barrier accepted a silently missing mailbox.'
    }

    Test-OfflineCase 'Distinct mailboxes sharing one address are left out before collection and stay represented' {
        $observed = & $module {
            $mailboxes = @(1..300 | ForEach-Object { [pscustomobject]@{PrimarySmtpAddress="user$_@example.test";UserPrincipalName="user$_@example.test";ExchangeGuid=[guid]::NewGuid().ToString()} })
            $mailboxes += [pscustomobject]@{PrimarySmtpAddress='shared@example.test';UserPrincipalName='shared@example.test';ExchangeGuid='11111111-1111-1111-1111-111111111111'}
            $mailboxes += [pscustomobject]@{PrimarySmtpAddress='Shared@Example.test';UserPrincipalName='shared@example.test';ExchangeGuid='22222222-2222-2222-2222-222222222222'}
            $mailboxes += [pscustomobject]@{PrimarySmtpAddress='repeat@example.test';UserPrincipalName='repeat@example.test';ExchangeGuid='33333333-3333-3333-3333-333333333333'}
            $mailboxes += [pscustomobject]@{PrimarySmtpAddress='repeat@example.test';UserPrincipalName='repeat@example.test';ExchangeGuid='33333333-3333-3333-3333-333333333333'}
            $resolution = Resolve-CalendarMailboxAddressConflicts -Mailboxes $mailboxes
            $kept = @($resolution.Mailboxes)
            $mainRows = @($kept | ForEach-Object { New-CalendarStatusRow -Mailbox $_.PrimarySmtpAddress -UPN $_.UserPrincipalName -Status 'NoCalendarFolder' -Message 'Synthetic.' })
            $conflictKeys = @($resolution.Conflicts | ForEach-Object { $_.CoverageKey })
            $errorRow = [pscustomobject]@{Mailbox='shared@example.test';UPN='shared@example.test'}
            $accepted = Assert-CalendarPermissionCoverage -Mailboxes $kept -ExportRows $mainRows -ErrorRows @($errorRow) -ProcessedCount $kept.Count -ConflictMailboxKeys $conflictKeys
            $refusedWithoutErrorRow = $false
            try { Assert-CalendarPermissionCoverage -Mailboxes $kept -ExportRows $mainRows -ErrorRows @() -ProcessedCount $kept.Count -ConflictMailboxKeys $conflictKeys | Out-Null } catch { $refusedWithoutErrorRow = $true }
            $refusedOldBehaviour = $false
            try { Assert-CalendarPermissionCoverage -Mailboxes $mailboxes -ExportRows $mainRows -ErrorRows @() -ProcessedCount $mailboxes.Count | Out-Null } catch { $refusedOldBehaviour = $_.Exception.Message -match 'duplicate coverage key' }
            $massRefused = $false
            $mass = @(1..10 | ForEach-Object { [pscustomobject]@{PrimarySmtpAddress="m$_@example.test";UserPrincipalName="m$_@example.test";ExchangeGuid=[guid]::NewGuid().ToString()} })
            $mass += [pscustomobject]@{PrimarySmtpAddress='m1@example.test';UserPrincipalName='m1@example.test';ExchangeGuid=[guid]::NewGuid().ToString()}
            try { Resolve-CalendarMailboxAddressConflicts -Mailboxes $mass | Out-Null } catch { $massRefused = $_.Exception.Message -match 'above the 1 % limit\. Collection not started' }
            [pscustomobject]@{Resolution=$resolution;Kept=$kept;Accepted=$accepted;RefusedWithoutErrorRow=$refusedWithoutErrorRow;RefusedOldBehaviour=$refusedOldBehaviour;MassRefused=$massRefused}
        }
        Assert-Offline ($observed.Kept.Count -eq 301) "Unexpected processed mailbox count: $($observed.Kept.Count)."
        Assert-Offline (@($observed.Kept | Where-Object { $_.PrimarySmtpAddress -match '^shared@' }).Count -eq 0) 'A mailbox with a shared address was still queued for collection.'
        Assert-Offline ($observed.Resolution.RepeatedEntries -eq 1 -and @($observed.Kept | Where-Object PrimarySmtpAddress -eq 'repeat@example.test').Count -eq 1) 'A repeated entry of the same mailbox was not kept exactly once.'
        Assert-Offline (@($observed.Resolution.Conflicts).Count -eq 1 -and $observed.Resolution.Conflicts[0].CoverageKey -ceq 'shared@example.test' -and $observed.Resolution.Conflicts[0].MailboxCount -eq 2 -and $observed.Resolution.Conflicts[0].ExchangeGuids -match '11111111.*22222222') 'Address conflict was not described with both ExchangeGuids.'
        Assert-Offline ($observed.Accepted.ExpectedCount -eq 302 -and $observed.Accepted.RepresentedCount -eq 302) 'Coverage did not count the conflict address as represented by its error row.'
        Assert-Offline $observed.RefusedWithoutErrorRow 'Coverage accepted a conflict address without its error row.'
        Assert-Offline $observed.RefusedOldBehaviour 'Coverage no longer refuses an unresolved duplicate address.'
        Assert-Offline $observed.MassRefused 'Mass address conflicts did not stop the run before collection.'
    }
}
finally {
    Remove-Module $module -Force
}

$results.ToArray() | Format-Table -AutoSize
if ($ResultPath) { $results.ToArray() | Export-Csv -LiteralPath $ResultPath -NoTypeInformation -Encoding UTF8 }
$failed = @($results | Where-Object { -not $_.Passed })
if ($failed.Count -gt 0) {
    throw ("{0} EXO calendar-permission offline test(s) failed." -f $failed.Count)
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCI9ssNKGkHuoPV
# FP/x8ASsPeyx1MZ6fh9KPSbCCQk9rKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIEPLzlbsInCk42DOgbUgJf18McSA18kzhrNQLhWcaBMWMA0GCSqG
# SIb3DQEBAQUABIIBgGgRrsI3CfN47gZ3KXFfIInWX2jTnwlXfx/5W2TCvruJcQ+K
# 0ww2Tn1h6T04MsVChrgRgxzao9kw3CR9XtkUAf6czjFLBtUYKNQVZaWDwUu98J9P
# 3Qizg9gaaxH6hu6soP/pvX1cQ7K5N7n8X0WJtIP8YCPHH6PKaK+JI2eZ1BPv1k2Z
# UO5XZ6EYxh2S5QDNond7Fgn62CRQ7xoFePzW++r35RMFLH1V1IzWLWFH9c+0SVHw
# e08WF6uY+MSw/UsCm9Qw5WD3qieULVyuhxDNyK7OUDPJT1ZfMi8H1MMThG1BbbhN
# uDJZpil5qySVWeYtioW1/ig12SVdQjs0efFleu7sn+23yaQPez476Bh2LEimjKvv
# KetKhAYdkVYX1TnPHmR2WnXPhmpblTWmTnMiFtgtpI218PXQ9/sAifzu10U/F6qq
# vLqtYllYwg0Hw0+XC4EjSvyJ9NHcEPaxcgvvSRSenhCqGEck3Q45jLOYzx11i/yz
# 2V8zX9uizPHax+uGgqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjExMzAwNzI2
# MjJaMC8GCSqGSIb3DQEJBDEiBCDSQYM3Z/GB9Y/t+GLUZUCec0Y7l27GSuSUtkuK
# xS+25TANBgkqhkiG9w0BAQEFAASCAgBXxjW+YG2kutTe7Df4f4nFV8zT9a713xrL
# fpR4jUwxORNDBWdHNdBVeAJCdBI0PSAmJApZi06Odf8aEosa8HOpDjxBFKEFxt23
# 0neFzmkLIdzGVSOIlTVyVcPjVaHarNFQ2CRgzSLM6hNwENIUU06TC7Aft/46S2Ce
# /Ki6oBH97JE5OC2KAvOvKGK/YNkGh1PYoBrA211xf2vj+4+20m/lrcjWI0WBcFxW
# zCoBUno/w3zBsyWVcP1X08MiYXXZCjAs4AcpDnV95PDJymqgYCjbYOfFYBJuoLGn
# uEbewxiEGWCAPYIw32u9fzhITuZiB1Fmahq9wsvDwuymjHNKfvEmGrjs5Qu+bcFE
# KtC2hZjJNCSZbrleVMkp2PmuW6CN2O8qOQLep7j+hVmCKYauP4luN/yAKwsprsGQ
# 7xzZi/B0a5+NjqR4efW44h+Ha36jwaVqjCW5DDOI+JyorZjD+TwTxTixXpcvwe1/
# Q5FQIKNtdvF+lPcfHjSZOH1aOxiXIJaOUqBjYHy++xMIZrD6eOzaN/NjpaGLt63Z
# jt/SSOdGnQT6jMJK1dwJJnjAAsFF/tO0hqIvnr5qqKyUa1hOtpbFcgWHCqKiM2oE
# kyqWdheB2urM3V05qAiQm9VABDNxK+vgsubo0UcQF7Tg3L4tKz5DRoRYiRHzGzAL
# VK72ESy7ZA==
# SIG # End signature block
