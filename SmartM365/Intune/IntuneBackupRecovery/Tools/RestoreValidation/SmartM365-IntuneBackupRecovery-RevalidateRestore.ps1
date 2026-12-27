#Requires -Version 7.2
<#
.SYNOPSIS
    Validates again, read-only, the objects a restore run created or updated: reads each target
    object and its children (no assignment), and compares them with the backup used by the run.

.DESCRIPTION
    Read-only by construction:
    - the Graph session is set to ReadOnly before any read: the engine refuses every method but GET;
    - the connected tenant id must equal -ConfirmTenant before anything is read;
    - only Test tenant profiles are accepted;
    - assignments are not read (pass -IncludeAssignments to read and compare them too);
    - every Graph request is journaled and logged (method, path, outcome; never a body).

    The run folder gives the backup path (report.json) and the target ids (journal). Objects
    whose references need a target inventory (groups, filters, custom scope tags...) are not
    validated by this tool: run a restore plan instead.

    Exit codes: 0 every object Verified; 2 Partial or Failed or not validated; 3 sign-in; 1 other.

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery-RevalidateRestore.ps1 -Tenant test -ConfirmTenant <test tenant id> -RunFolder '<runs>\<tenant>\20261218-110000-a1b2c3'
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Tenant,
    [Parameter(Mandatory = $true)][string]$ConfirmTenant,
    [Parameter(Mandatory = $true)][string]$RunFolder,
    # Validate only this target object of the run.
    [string]$TargetId = '',
    [switch]$IncludeAssignments,
    [string]$ConfigPath = '',
    [switch]$UseDeviceCode
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$appRoot = Split-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -Parent
foreach ($module in @('Core', 'Catalog', 'Graph', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters', 'Backup', 'Validate', 'Mapping', 'Restore', 'Protection')) {
    $file = if ($module.Contains('\')) { $module + '.psm1' } else { 'Modules\SmartM365.IntuneBackupRecovery.{0}.psm1' -f $module }
    Import-Module (Join-Path $appRoot $file) -Force
}

$exitCode = 0
$connected = $false
try {
    if (-not $ConfigPath) { $ConfigPath = Join-Path $appRoot 'SmartM365-IntuneBackupRecovery.config.json' }
    $config = Import-IbrConfiguration -ConfigPath $ConfigPath -TemplatePath (Join-Path $appRoot 'SmartM365-IntuneBackupRecovery.config.json.template')
    $logPath = Initialize-IbrLog -Directory (Resolve-IbrPath -Path ([string]$config.Paths.LogDirectory) -BaseDirectory $appRoot) -MaxFiles ([int]$config.Logging.MaxLogFiles)
    Write-IbrLog ('Revalidate restore (read-only). Run={0}; Log={1}' -f $RunFolder, $logPath)

    $tenantProfile = Get-IbrTenantProfile -Config $config -Tenant $Tenant
    if ([string]$tenantProfile.Environment -ne 'Test') { throw ("Tenant profile '{0}' is not a Test tenant profile: refused." -f $tenantProfile.Name) }
    if (-not (Test-Path -LiteralPath (Join-Path $RunFolder 'report.json'))) { throw "No report.json in $RunFolder." }
    $report = Get-Content -LiteralPath (Join-Path $RunFolder 'report.json') -Raw | ConvertFrom-Json
    if ([string]$report.targetTenantId -ne $ConfirmTenant) { throw ('The run targets tenant {0}, not -ConfirmTenant {1}.' -f $report.targetTenantId, $ConfirmTenant) }

    $catalog = Import-IbrCatalog -Path (Join-Path $appRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
    $source = Import-IbrRestoreSource -Path ([string]$report.backupPath) -Catalog $catalog
    $items = @($report.items | Where-Object { $_.status -eq 'Succeeded' -and $_.targetId -and $_.action -in @('Create', 'Update') -and (-not $TargetId -or $_.targetId -eq $TargetId) })
    if ($items.Count -eq 0) { throw 'No created or updated object of the run to validate.' }
    $types = @($catalog.types | Where-Object { $_.key -in @($items.typeKey) })
    $scopes = @(Get-IbrRequiredReadPermission -Types $types | Select-Object -Unique)
    Write-IbrLog ('Backup={0}; objects to validate={1}; permissions={2}' -f $source.Path, $items.Count, ($scopes -join ', '))

    Set-IbrGraphSettings -BaseUri ([string]$config.Graph.BaseUri) -V1BaseUri ([string]$config.Graph.V1BaseUri) -MaxRetries ([int]$config.Graph.MaxRetries)
    try { $connection = Connect-IbrGraph -TenantProfile $tenantProfile -Scopes $scopes -UseDeviceCode:$UseDeviceCode }
    catch { $exitCode = 3; throw }
    $connected = $true
    Set-IbrGraphSessionMode -Mode ReadOnly -Confirm:$false
    Start-IbrGraphRequestJournal -Confirm:$false
    if ($connection.TenantId -ne $ConfirmTenant) { throw ('-ConfirmTenant {0} does not match the connected tenant {1}. Nothing was read.' -f $ConfirmTenant, $connection.TenantId) }
    Write-IbrLog ('Connected tenant id: {0}. Graph session mode {1}, every request journaled.' -f $connection.TenantId, (Get-IbrGraphSessionMode))

    # References that need no target inventory: global kinds and the Default scope tag.
    $globalKinds = @($catalog.externalReferenceKinds | Where-Object { $_ -ne 'Group' })
    $emptyInventory = [pscustomobject]@{ Items = @{}; Errors = @{} }
    $map = New-IbrReferenceMap -Source $source -Catalog $catalog -Inventory $emptyInventory -TargetTenantId $connection.TenantId

    $verified = 0
    foreach ($entry in $items) {
        $sourceItem = @($source.Items | Where-Object { $_.TypeKey -eq $entry.typeKey -and $_.SourceId -eq $entry.sourceId }) | Select-Object -First 1
        if ($null -eq $sourceItem) { Write-IbrLog ('{0}: not found in the backup, not validated.' -f $entry.displayName) -Level ERROR; $exitCode = 2; continue }
        $needInventory = @($sourceItem.Envelope.ibr.references | Where-Object { ($IncludeAssignments -or -not ([string]$_.path).StartsWith('assignments[')) -and $_.kind -notin $globalKinds -and -not ($_.kind -eq 'ScopeTag' -and [string]$_.id -eq '0') })
        if ($needInventory.Count -gt 0) { Write-IbrLog ('{0}: references need a target inventory ({1}), not validated by this tool.' -f $entry.displayName, (($needInventory | ForEach-Object kind | Select-Object -Unique) -join ', ')) -Level WARN; $exitCode = 2; continue }

        $expected = Get-IbrMappedObject -Envelope $sourceItem.Envelope -Type $sourceItem.Type -Map $map
        # Same read as the backup and the restore validation; without assignments unless asked.
        $readType = Copy-IbrJsonValue $sourceItem.Type
        if (-not $IncludeAssignments) { $readType.assignments = $null }
        $state = Get-IbrTargetObjectState -Type $readType -EndpointPath ([string]$sourceItem.Envelope.ibr.endpoint) -TargetId ([string]$entry.targetId)
        if ($null -eq $state) { Write-IbrLog ('{0} {1}: Failed - object not found in the target.' -f $entry.displayName, $entry.targetId) -Level ERROR; $exitCode = 2; continue }

        $normalized = [Collections.Generic.List[string]]::new()
        $secrets = Get-IbrSecretComparison -Envelope $sourceItem.Envelope -ExpectedObject $expected -ActualObject $state.Body
        $differences = @(Get-IbrRestoreDifference -Type $sourceItem.Type -ExpectedObject $expected -ActualObject $secrets.Object -Normalized $normalized)
        $result = Get-IbrValidationStatus -Difference $differences -DocumentedPath @(Get-IbrDocumentedRestorePath -Type $sourceItem.Type -Envelope $sourceItem.Envelope)
        $undocumented = [Collections.Generic.List[string]]::new([string[]]@($result.undocumented))
        $result.documented = @(@($result.documented) + @($secrets.Documented))
        if ($IncludeAssignments) {
            # Only global targets here (checked above): the assignment set must be the same.
            $assignmentDiff = Compare-IbrAssignmentSet -Expected @($sourceItem.Envelope.assignments) -Actual @($state.Assignments)
            foreach ($key in @($assignmentDiff.missing)) { $undocumented.Add('assignment missing: ' + $key) }
            foreach ($change in @($assignmentDiff.changed)) { $undocumented.Add('assignment changed: ' + $change) }
            foreach ($key in @($assignmentDiff.extra)) { $undocumented.Add('assignment not expected: ' + $key) }
        }
        $status = if ($undocumented.Count -gt 0) { 'Failed' } elseif (@($result.documented).Count -gt 0) { 'Partial' } else { 'Verified' }
        foreach ($path in $normalized) { Write-IbrLog ('{0}: optional annotation normalized (declared type, absent on one side): {1}' -f $entry.displayName, $path) }
        foreach ($label in $undocumented) { Write-IbrLog ('{0}: difference {1}' -f $entry.displayName, $label) -Level ERROR }
        foreach ($label in @($result.documented)) { Write-IbrLog ('{0}: documented difference {1}' -f $entry.displayName, $label) -Level WARN }
        Write-IbrLog ('{0} {1} {2}: {3}; differences={4}; normalized={5}' -f $entry.typeKey, $entry.displayName, $entry.targetId, $status, ($undocumented.Count + @($result.documented).Count), $normalized.Count) -Level $(if ($status -eq 'Verified') { 'INFO' } else { 'WARN' })
        if ($status -eq 'Verified') { $verified++ } else { $exitCode = 2 }
    }
    Write-IbrLog ('Revalidation: {0} of {1} object(s) Verified. Nothing was written.' -f $verified, $items.Count)
}
catch {
    if ($exitCode -eq 0) { $exitCode = 1 }
    Write-IbrLog $_.Exception.Message -Level ERROR
}
finally {
    if ($connected) {
        $journal = @(Get-IbrGraphRequestJournal)
        foreach ($request in $journal) { Write-IbrLog ('Graph request: {0} {1}{2} -> {3}' -f $request.method, $request.path, $request.query, $request.outcome) }
        Write-IbrLog ('Graph requests: {0} in all, {1} GET, {2} other.' -f $journal.Count, @($journal | Where-Object method -eq 'GET').Count, @($journal | Where-Object method -ne 'GET').Count)
        Stop-IbrGraphRequestJournal -Confirm:$false
        Disconnect-IbrGraph
    }
}
exit $exitCode

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB/9WEnEqUVfn2H
# 4/qIDM8bcUeD4O5FgfECRLnXmBrrb6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIFebWwF20HZA05Dhr6Cjz9NHrOLw3j/x1kkOd9Ki9yAvMA0GCSqG
# SIb3DQEBAQUABIIBgGj9Qc0dDMOoIJKjYwE8BLemkZwUv+xp5mIX11RHguZ8r7/E
# F5/FA/1e3nhqVW+KJtSVl5Yulgzf2hEwd1rJoRqRskUW3uIp8fh3/Zoph3qXs0I2
# P+to+dB8SMM9ngF2JqrF8/xaKZ3OtYPwaFKzGtQl2Q9vPCjWPchkolfs6+Is/UlC
# 4Ht8byyaruyLjRwm6nxMy1aI4W6uZSZRIFbEZcPG27L35d4/mgh1odRbcLVvvufD
# iWcIulugLdtnKY3AV6Dg+eYP4YKf2PX6yZyLWQVWjO74vfcMnMctghpKdJtDv/p8
# xSde9T1uCs1UepsxIFLnZaPyoBXV+tL3YBYnsaoZhJY8iNpWTx+kx1m1SLWasHzb
# t5NVht5RwitZLo7ewnn1TRTwLtaZ5h7IjMgztr83+SpjEd6lFxibRixpO1l7Nm7J
# lZ6Y7nN8P6OLgM39V7W3OatFEFv8/lDT2o6hhgjdg/HT3aTswIvf3UaBivXt1pCk
# lDje3Qh6yFTE21byJqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# NDBaMC8GCSqGSIb3DQEJBDEiBCAY9yUta/dp5j0WtjQb2Y1Ct8knmhZgu1+X1NvY
# GxT42zANBgkqhkiG9w0BAQEFAASCAgCu66uDznHK/1GUOMKExrjJL2qE6JPhdj+I
# Chqx+f6Eq8+UGuPE1R+mUmHmPLAj/8pl63rox/G/NOUMY8iepmWWXiy3EmJZIwnV
# ZhTqZGUE2G0rzg6fjvSw+rdoba920Yyv9E1BCo1WbV3LatCLufMOt5IdTPk/lduU
# 9G4i4i/QYTa/ErN56qvp4Dq2QVe+oGI24U4WPUJdk3V8MRyOi/MU6ot+G1tkDiHt
# 7yIH4STFA1MPpUorSvh2o9+0+pNivupdyXFKFER8IeM123SCNNBvxI9mVm7LBaI3
# rVVe0WTUJ+gc9eun+/HDfjrPxCvTh2rH3QrhnU+Bd1K9kAYkRYp5C2xqBctAD1gl
# TJPoXusGz0hqO0GvcefxCtzsBlButHwHTibOQno+7zw18qyb+1fpWbRUBY2vzfIQ
# rlgnN0WSgv87OYQOJlmoshdKwR2XUh3ltqKtHp5jOqFs+yy0h+pTAj7KotOjlMZg
# uW8hqBOV8rkkHHuhhylF0QpUhNjISTvOf9DEWa1Nti/D+2km00iwbcGtTJ0FLfzA
# xARiBT5DjBp3+5qG3S8ZE8U2FX78OqM7y4avxZv76oRWtI2Uo0+6nI+fu4mUg0Ta
# /xPcYyzSz8AXyLOaCshKRmAs0VxNktPg/Q6EmIAHdI09SURDzBKElKdhPicwZKKr
# 1Qf8qrhUnQ==
# SIG # End signature block
