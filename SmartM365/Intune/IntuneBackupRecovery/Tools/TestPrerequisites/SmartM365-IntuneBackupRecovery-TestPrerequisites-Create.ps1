#Requires -Version 7.2
<#
.SYNOPSIS
    Creates the fictitious IBR-TEST groups, assignment filter and scope tag that the restore
    validation scenarios need, in a Test tenant only.

.DESCRIPTION
    Objects come from SmartM365.IntuneBackupRecovery.TestPrerequisites.json (every name starts
    with 'IBR-TEST - '). The script:
    - refuses any tenant profile that is not Environment=Test, not BackupOnly, delegated;
    - with -WhatIf: signs in with read permissions only, shows the plan, writes nothing;
    - without -WhatIf: needs -ConfirmTenant <tenant id>, checks it against the connected tenant
      and checks the write permissions before any write, then asks for confirmation;
    - is idempotent: an object already created (marker with its key in the description) is
      reused, an object with the same name that it did not create is a conflict and stops it;
    - records every created object with its id in an inventory JSON file, used by the removal
      script. The inventory is outside the repository (%LOCALAPPDATA% by default).

    Exit codes: 0 done (or plan shown); 2 conflict or failed object; 3 sign-in; 1 other error.

.EXAMPLE
    # Offline: list the planned objects and permissions, no connection.
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery-TestPrerequisites-Create.ps1 -ListObjects

.EXAMPLE
    # Read only: sign in to the test profile and show what would be created.
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery-TestPrerequisites-Create.ps1 -Tenant test -WhatIf

.EXAMPLE
    # Create, after the plan was reviewed.
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery-TestPrerequisites-Create.ps1 -Tenant test -ConfirmTenant <tenant id>
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [string]$Tenant = 'test',
    [string]$ConfirmTenant = '',
    [string]$ConfigPath = '',
    [string]$DefinitionPath = '',
    [string]$InventoryPath = '',
    [switch]$UseDeviceCode,
    [switch]$ListObjects
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
# -WhatIf is handled by this script and the Graph read-only lock; it is not passed on to the
# commands it calls (module loading and property reads would print noise lines).
$whatIf = [bool]$WhatIfPreference
$WhatIfPreference = $false
$toolRoot = $PSScriptRoot
$appRoot = Split-Path -Path (Split-Path -Path $toolRoot -Parent) -Parent
$exitCode = 0
$connected = $false
$guardEnabled = $false
try {
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1') -Force
    Import-Module (Join-Path $toolRoot 'SmartM365.IntuneBackupRecovery.TestPrerequisites.psm1') -Force
    if (-not $DefinitionPath) { $DefinitionPath = Join-Path $toolRoot 'SmartM365.IntuneBackupRecovery.TestPrerequisites.json' }
    $definition = Import-IbrPrereqDefinition -Path $DefinitionPath

    if ($ListObjects) {
        Write-Host 'IBR-TEST objects to create (fictitious, Test tenant only):'
        $definition.objects | Select-Object kind, displayName, key, @{ n = 'details'; e = { if ($_.kind -eq 'Group') { 'security group, assigned, no member, mail ' + $_.mailNickname } elseif ($_.kind -eq 'AssignmentFilter') { $_.platform + ' ' + $_.rule } else { 'scope tag' } } }, purpose | Format-Table -AutoSize -Wrap | Out-Host
        Write-Host 'Must not exist:'
        @($definition.mustNotExist) | Select-Object kind, displayName, purpose | Format-Table -AutoSize -Wrap | Out-Host
        Write-Host ('Delegated permissions, -WhatIf : {0}' -f ((Get-IbrPrereqPermission) -join ', '))
        Write-Host ('Delegated permissions, create  : {0}' -f ((Get-IbrPrereqPermission -Write) -join ', '))
        exit 0
    }

    if (-not $ConfigPath) { $ConfigPath = Join-Path $appRoot 'SmartM365-IntuneBackupRecovery.config.json' }
    $config = Import-IbrConfiguration -ConfigPath $ConfigPath -TemplatePath (Join-Path $appRoot 'SmartM365-IntuneBackupRecovery.config.json.template')
    $logDirectory = Resolve-IbrPath -Path ([string]$config.Paths.LogDirectory) -BaseDirectory $appRoot
    $logPath = Initialize-IbrLog -Directory $logDirectory -BaseName 'SmartM365-IntuneBackupRecovery-TestPrerequisites' -MaxFiles ([int]$config.Logging.MaxLogFiles)
    $tenantProfile = Get-IbrTenantProfile -Config $config -Tenant $Tenant
    Assert-IbrPrereqTargetProfile -TenantProfile $tenantProfile
    if (-not $whatIf) { Assert-IbrPrereqConfirmTenant -ConfirmTenant $ConfirmTenant }
    Write-IbrLog ('IBR-TEST prerequisites, create. Profile={0}; WhatIf={1}; Log={2}' -f $tenantProfile.Name, $whatIf, $logPath)

    $scopes = @(Get-IbrPrereqPermission -Write:(-not $whatIf))
    Write-IbrLog ('Permissions requested: {0}' -f ($scopes -join ', '))
    Set-IbrGraphSettings -BaseUri ([string]$config.Graph.BaseUri) -V1BaseUri ([string]$config.Graph.V1BaseUri) -MaxRetries ([int]$config.Graph.MaxRetries)
    try { $connection = Connect-IbrGraph -TenantProfile $tenantProfile -Scopes $scopes -UseDeviceCode:$UseDeviceCode }
    catch { $exitCode = 3; throw }
    $connected = $true
    Write-IbrLog ('Connected tenant id: {0}; account: {1}' -f $connection.TenantId, $connection.Identity)
    $checkedTenant = Assert-IbrPrereqConnectedTenant -TenantProfile $tenantProfile -ConnectedTenantId $connection.TenantId
    Write-IbrLog ('Tenant identity checked: the connected tenant {0} is the tenant of profile {1} ({2}).' -f $checkedTenant, $tenantProfile.Name, $tenantProfile.TenantId)
    if ($whatIf) {
        Enable-IbrPrereqReadOnlyGuard
        $guardEnabled = $true
        Write-IbrLog ('Simulation lock: Graph session mode {0} (the engine refuses every method but GET), GET-only transport, every request journaled.' -f (Get-IbrGraphSessionMode))
    }
    else {
        Enable-IbrPrereqRequestGuard -Mode Create
        $guardEnabled = $true
        Write-IbrLog ('Request lock: only the GET requests of the tool and the {0} requests of the IBR-TEST objects are sent; any other request stops the run; every request journaled.' -f 'Create')
    }
    if ($ConfirmTenant) { Assert-IbrPrereqConfirmTenant -ConfirmTenant $ConfirmTenant -ConnectedTenantId $connection.TenantId }
    $missing = @(Get-IbrPrereqMissingPermission -Required (Get-IbrPrereqPermission -Write) -Granted $connection.Scopes)
    if ($missing.Count -gt 0) {
        $message = 'Write permissions not granted: {0}.' -f ($missing -join ', ')
        if (-not $whatIf) { throw ($message + ' Nothing was written.') }
        Write-IbrLog ($message + ' They are needed to create (an administrator consents at the first run).') -Level WARN
    }

    if (-not $InventoryPath) { $InventoryPath = Get-IbrPrereqDefaultInventoryPath -TenantId $connection.TenantId }
    $inventory = Read-IbrPrereqInventory -Path $InventoryPath -TenantId $connection.TenantId
    if ($null -eq $inventory) { $inventory = New-IbrPrereqInventory -TenantId $connection.TenantId -TenantProfileName $tenantProfile.Name }
    $existing = Get-IbrPrereqTenantObject
    $plan = @(New-IbrPrereqPlan -Definition $definition -Existing $existing -Inventory $inventory)
    $plan | Select-Object action, kind, displayName, key, id, reason | Format-Table -AutoSize -Wrap | Out-Host
    foreach ($item in $plan) { Write-IbrLog ('Plan: {0} {1} {2} {3} {4}' -f $item.action, $item.kind, $item.displayName, $item.id, $item.reason) -Level $(if ($item.action -in @('Conflict', 'Warning')) { 'WARN' } else { 'INFO' }) }
    Write-IbrLog ('Inventory: {0}' -f $InventoryPath)

    $conflicts = @($plan | Where-Object action -eq 'Conflict')
    $toWrite = @($plan | Where-Object action -in @('Create', 'Adopt'))
    if ($conflicts.Count -gt 0) {
        Write-IbrLog ('{0} conflict(s): nothing is written. Resolve them by hand, then run again.' -f $conflicts.Count) -Level ERROR
        $exitCode = 2
    }
    elseif ($whatIf) {
        Write-IbrLog ('WhatIf: {0} object(s) would be created, {1} added to the inventory. Nothing was written.' -f @($plan | Where-Object action -eq 'Create').Count, @($plan | Where-Object action -eq 'Adopt').Count)
    }
    elseif ($toWrite.Count -eq 0) {
        Write-IbrLog 'Every IBR-TEST object already exists: nothing to do.'
    }
    elseif ($PSCmdlet.ShouldProcess(('tenant {0} ({1})' -f $connection.TenantId, $tenantProfile.Name), ('Create {0} IBR-TEST object(s) and record them in {1}' -f $toWrite.Count, $InventoryPath))) {
        $results = @(Invoke-IbrPrereqCreate -Definition $definition -Plan $plan -Inventory $inventory -InventoryPath $InventoryPath -Confirm:$false)
        $results | Select-Object status, displayName, key, id, message | Format-Table -AutoSize -Wrap | Out-Host
        $failed = @($results | Where-Object status -notin @('Created', 'Adopted')).Count + @($toWrite).Count - @($results).Count
        Write-IbrLog ('Created={0}; Adopted={1}; Failed={2}; Inventory={3}' -f @($results | Where-Object status -eq 'Created').Count, @($results | Where-Object status -eq 'Adopted').Count, $failed, $InventoryPath)
        if ($failed -gt 0) { $exitCode = 2 }
    }
    else {
        Write-IbrLog 'Not confirmed: nothing was written.'
    }
}
catch {
    if ($exitCode -eq 0) { $exitCode = 1 }
    $message = 'IBR-TEST prerequisites, create failed: ' + $_.Exception.Message
    if (Get-Command -Name Write-IbrLog -ErrorAction SilentlyContinue) { Write-IbrLog $message -Level ERROR } else { Write-Error $message -ErrorAction Continue }
}
finally {
    if ($guardEnabled) {
        $journal = @(Get-IbrPrereqRequestJournal)
        foreach ($request in $journal) { Write-IbrLog ('Graph request: {0} {1}{2} -> {3}' -f $request.method, $request.path, $request.query, $request.outcome) }
        Write-IbrLog ('Graph requests: {0} in all, {1} GET, {2} other (refused: {3}).' -f $journal.Count, @($journal | Where-Object method -eq 'GET').Count, @($journal | Where-Object method -ne 'GET').Count, @($journal | Where-Object outcome -eq 'Refused').Count)
        if (Test-IbrPrereqGuardTripped) { Write-IbrLog 'An unexpected request was refused: the run was stopped.' -Level ERROR; $exitCode = 2 }
        Disable-IbrPrereqReadOnlyGuard
    }
    if ($connected) { Disconnect-IbrGraph }
}
exit $exitCode

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBKzRBa+vH356oo
# gWv9M9cgZYryWonuzsrtpSfVxSPaL6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIOZSWQS77H9Gvmi3O/eIiR/QStiL4b9iYc4TlDaV7+b+MA0GCSqG
# SIb3DQEBAQUABIIBgHOMUHo5CM/h5U5y8E5qEwXpG9c7GYqj4uKy0q5TAt2kUVCk
# cSzNDjRgrVKuKSOQCYWq0BTLVEfsLey3GPSqAl82teky4rGE7cvIe8zDKGINZXYx
# s8RcWaH20FDuJDFxS4G/iV21X4fAgBo3mxEPSLI92Amg6njDNjq7vA1TwCR4ZxnF
# VN1wte7I7K326Rz4eEIgW7Kd3r3lSiDPWmoziKjpUsBanq+Jwp4/vkOEFES7imiS
# CC7T2zlD2Hb9qFxpJxhfjzs2b0qHltIisVZ3CTipOYG3h0bG8oENtjrHXQqUrqDX
# tXIqxECDm2Zwlf1Tmp7HguShT7zwOHl3o/JxHIvOCW02rl73CGj7ldBpMOJqCWs7
# i8V2DYFdJhaTNj5Jb55y9mss55iDVyyYp+jhEIosCIzXHnCLFw55AFVrtvH6Im5x
# DRXzJHfdfeyCnGsKdRPfbhBGwCocQ5tMk3mpvGxI7FJhSiqibBxOzljlrXlTpwfP
# 9eLjFpV4hka/03SeHaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# NDBaMC8GCSqGSIb3DQEJBDEiBCAmFgnmUJT0i5rpcRzxxeZtLgqX/nSNiX5+GcuL
# KLVFcDANBgkqhkiG9w0BAQEFAASCAgA/wc3BTZH+VhZBX5hCGCx4sg4arIaZEZQI
# DrIYVJPr90mliMhbyEigvTNbRj96TNeS81gK1DjtWxv3wN6/11n6mACxyUWD5yRv
# AaEypOiRjX/O4gyX8DviUjGfqzIXjsnPR7gY1iBx4mO6dsJkZpBtbCVMM/lLZfso
# yXf9JzuQuSLWkSyCKyCYOK3WBPltF4pngVsU5JeXJDeY71pXoYxyFGJQ7UomRhJb
# op6iexcnAtRXBFB913OwvAusr6dll2mwRb0mUwSRoZ3HqTXLYt+Za0mHtcnuW08L
# 7YZyiVtLwIhJlR0T1BEzsayERpaLnrn2XhHweEi371c1BzgbXUGYR1at1PjS5R32
# 0Ljz+PMs0paK3g3hYU5e5thEWrJdR6HRu+nT/TnN/W2DxWFJYy5IitI1volITs8s
# fdH5z51fUovisNa4rglt7PtREE1n0eI2IxaOPCNALpkd7rnG8aKbXsuoTr6r0w8W
# 2uuXpAoQJVjDuuQyci8JM91w0zWDpTiMDplaX0EfDdKg8oDQ4Rud89tPbo1PHGtm
# 1YFxwytfeJwylpuGKa2nXX7Yg2nHYT8wwwo9opY7ytEILNzlojvPSk5G5R9M8sdr
# 6XPsR3OgWUxsOvShhVMRzvXLUFYEJDgxi52tvLpCV9xP1aDDd4UxX1BvOhNwUMri
# /JCii2EO5A==
# SIG # End signature block
