#Requires -Version 7.5
<#
.SYNOPSIS
    Steps shared by the command line and the window of Smart Intune Assessment & Design: read a
    tenant, assess a collection, write the documents. Both give the same result.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
Set-StrictMode -Version Latest
foreach ($name in 'Core', 'Catalog', 'Graph', 'Tenant', 'Collect', 'Decisions', 'Questions', 'Assessment', 'Anonymize', 'Document', 'Docx', 'Xlsx') {
    Import-Module (Join-Path $PSScriptRoot "SmartM365.IntuneAssessmentDesign.$name.psm1") -Scope Local
}

function Get-IadDataRoot {
    # In the Documents folder of the person, also when Windows moved it, to OneDrive for example.
    return (Join-Path ([Environment]::GetFolderPath('MyDocuments', 'DoNotVerify')) 'SmartM365\IntuneAssessmentDesign')
}

function Write-IadOldFileNotice {
    <#
    .SYNOPSIS
        Says which results are old: collections after 90 days (the last 3 left out), assessments after
        one year, documents after 30 days, because they are not encrypted. Nothing is ever deleted.
    #>
    param([Parameter(Mandatory = $true)][string]$DataRoot)
    foreach ($kind in @{ Name = 'Collections'; Days = 90; Keep = 3 }, @{ Name = 'Assessments'; Days = 365; Keep = 0 }, @{ Name = 'Documents'; Days = 30; Keep = 0 }) {
        $folder = Join-Path $DataRoot $kind.Name
        if (-not (Test-Path -LiteralPath $folder -PathType Container)) { continue }
        $old = @(Get-ChildItem -LiteralPath $folder | Sort-Object LastWriteTime -Descending | Select-Object -Skip $kind.Keep | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-$kind.Days) })
        if ($old.Count -gt 0) { Write-IadLog -Level WARN ('{0} item(s) older than {1} days in {2}: delete them yourself when they are no longer needed.' -f $old.Count, $kind.Days, $folder) }
    }
}

function Assert-IadProfileProtection {
    <#
    .SYNOPSIS
        Checked before the sign-in: a long read is never lost for a missing password.
    #>
    param([Parameter(Mandatory = $true)]$TenantProfile, [AllowNull()][psobject]$Protection, [AllowNull()][psobject]$PlaintextAcceptance)
    if ($null -ne $Protection -or $null -ne $PlaintextAcceptance) { return }
    if ($TenantProfile.RequireEncryption -or -not (Test-IadPlaintextAllowed -Tenant ([pscustomobject]@{ environment = $TenantProfile.Environment }))) { throw (New-IadException -ExitCode 5 -Message "The collection of the profile '$($TenantProfile.Name)' must be encrypted: give a password (-ArchivePassword), a certificate (-CertificateThumbprint), or accept the risks of files without encryption (-NoEncryption).") }
}

function Invoke-IadTenantCollection {
    <#
    .SYNOPSIS
        Signs in, reads a tenant with GET requests only, signs out and writes the collection.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$TenantProfile, [AllowEmptyCollection()][string[]]$TypeKey = @(), [AllowNull()][psobject]$Protection, [Parameter(Mandatory = $true)][string]$DataRoot, [AllowNull()][psobject]$PlaintextAcceptance)
    Assert-IadProfileProtection -TenantProfile $TenantProfile -Protection $Protection -PlaintextAcceptance $PlaintextAcceptance
    if ($null -ne $PlaintextAcceptance) { $Protection = $null }
    Clear-IadGraphJournal
    Write-IadProgress -Step SignIn
    try {
        $session = Connect-IadGraph -TenantProfile $TenantProfile -Scope (Get-IadReadPermission -TypeKey $TypeKey)
        $source = Read-IadTenantSource -TenantProfile $TenantProfile -TypeKey $TypeKey
    }
    finally {
        Disconnect-IadGraph
        $journal = Get-IadGraphJournal
        if ($journal.Count -gt 0) {
            $journalFile = Join-Path $DataRoot ('Logs\Requests-{0:yyyyMMdd-HHmmss}.json' -f (Get-Date))
            Save-IadJsonFile -Path $journalFile -InputObject $journal
            Write-IadLog ('{0} requests sent to Microsoft Graph: {1}. List: {2}' -f $journal.Count, (@($journal | Group-Object method | ForEach-Object { "$($_.Name) $($_.Count)" }) -join ', '), $journalFile)
        }
    }
    $source | Add-Member -NotePropertyName identity -NotePropertyValue ([ordered]@{ authType = $session.AuthType; writeRights = $session.WriteRights; missingRights = $session.MissingRights })
    Set-IadPlaintextAcceptance -Tenant $source.tenant -Acceptance $PlaintextAcceptance
    $target = Join-Path $DataRoot ('Collections\{0}-{1:yyyyMMdd-HHmmss}{2}' -f (Get-IadSafeFileName -Name $TenantProfile.Name), (Get-Date), $(if ($null -ne $Protection) { '.iadenc' } else { '' }))
    [void][IO.Directory]::CreateDirectory((Split-Path $target -Parent))
    Write-IadProgress -Step SaveCollection
    [void](New-IadCollection -Source $source -Path $target -Protection $Protection)
    Write-IadLog "Collection written: $target"
    return [pscustomobject]@{ Path = $target; WriteRights = @($session.WriteRights); MissingRights = @($session.MissingRights); NotRead = @($source.types | Where-Object state -In 'Denied', 'Failed').Count; GroupsNotRead = [bool](Get-IadObjectPropertyOrDefault $source 'groupsNotRead' $false); Requests = $journal.Count }
}

function Invoke-IadCollectionAssessment {
    <#
    .SYNOPSIS
        Applies the rules to a collection, keeps the decisions of an earlier assessment, saves the result.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Collection, [AllowNull()]$Previous, [AllowNull()][psobject]$Protection, [Parameter(Mandatory = $true)][string]$DataRoot, [AllowNull()][psobject]$PlaintextAcceptance)
    if ($null -ne $PlaintextAcceptance) { $Protection = $null }
    elseif ($null -eq $Protection -and ($Collection.Encrypted -or ($null -ne $Previous -and $Previous.Encrypted))) { throw (New-IadException -ExitCode 5 -Message 'The source is encrypted: the assessment must be encrypted too, or accept the risks of files without encryption (-NoEncryption).') }
    $assessment = New-IadAssessment -Collection $Collection -RuleSet (Get-IadRuleSet)
    # Without encryption, the acceptance of the collection stays valid for its assessment.
    if ($null -ne $PlaintextAcceptance -or $null -ne $Protection) { Set-IadPlaintextAcceptance -Tenant $assessment.collection.tenant -Acceptance $PlaintextAcceptance }
    $decisions = if ($null -ne $Previous) { Copy-IadDecision -Assessment $assessment -Previous $Previous.Assessment -PreviousDecisionSet $Previous.Decisions } else { New-IadDecisionSet -AssessmentId $assessment.assessmentId }
    $assessment = Get-IadAnsweredAssessment -Assessment $assessment -DecisionSet $decisions
    $target = Join-Path $DataRoot ('Assessments\{0}{1}' -f $assessment.assessmentId, $(if ($null -ne $Protection) { '.iadenc' } else { '' }))
    Write-IadProgress -Step SaveAssessment
    $saved = Save-IadAssessment -Assessment $assessment -DecisionSet $decisions -Path $target -Protection $Protection
    Write-IadLog "Assessment written: $saved"
    return [pscustomobject]@{ Assessment = $assessment; Decisions = $decisions; Encrypted = ($null -ne $Protection); Path = $saved }
}

function Export-IadDocument {
    <#
    .SYNOPSIS
        Writes the Word and Excel documents of an opened assessment. Returns the files. Everything is
        built before the first file is written: a refusal leaves no partial result.
    .PARAMETER Anonymize
        Replaces the names by aliases. The list of aliases is saved with the decisions of the
        assessment (Protection is needed when it is encrypted), never in a document.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Opened, [Parameter(Mandatory = $true)][ValidateSet('AsIs', 'Target', 'Changes')][string[]]$Kind,
        [Parameter(Mandatory = $true)][ValidateSet('en', 'fr')][string]$Language, [switch]$Draft, [Parameter(Mandatory = $true)][string]$DataRoot,
        [ValidateSet('Summary', 'Standard', 'Full')][string]$Detail = 'Standard', [int]$AppendixLimit = 1000,
        [switch]$Anonymize, [AllowEmptyCollection()][string[]]$Term = @(), [AllowNull()][psobject]$Protection
    )
    $assessment = $Opened.Assessment
    $decisions = $Opened.Decisions
    if ($Anonymize) {
        $anonymous = New-IadAnonymousCopy -Assessment $assessment -DecisionSet $decisions -Term $Term
        $assessment = $anonymous.Assessment
        $decisions = $anonymous.Decisions
    }
    $models = [ordered]@{}
    foreach ($item in $Kind) {
        $models[$item] = if ($item -eq 'Changes') { New-IadChangeWorkbook -Assessment $assessment -DecisionSet $decisions -Language $Language } else { New-IadDesignDocument -Assessment $assessment -DecisionSet $decisions -Kind $item -Language $Language -Draft:$Draft -Detail $Detail -AppendixLimit $AppendixLimit }
    }
    $remaining = @()
    if ($Anonymize) {
        $remaining = Find-IadRemainingName -Alias $anonymous.Aliases -Text (Get-IadModelText -Model @($models.Values | ForEach-Object { $_ }))
        if ($anonymous.Changed) {
            $stored = Copy-IadJsonValue -Value $Opened.Decisions
            $stored | Add-Member -NotePropertyName aliases -NotePropertyValue $anonymous.Aliases -Force
            [void](Save-IadAssessment -Assessment $Opened.Assessment -DecisionSet $stored -Path $Opened.Path -Protection $(if ($Opened.Encrypted) { $Protection } else { $null }))
            $Opened.Decisions = $stored
        }
        Write-IadLog ('{0} aliases, kept with the assessment only.' -f $anonymous.Aliases.Count)
        if ($remaining.Count -gt 0) { Write-IadLog -Level WARN ('{0} name(s) can still be in the documents.' -f $remaining.Count); Write-IadLog -ConsoleOnly -Level WARN ('Names to look for: {0}' -f ($remaining -join ', ')) }
        Write-IadLog -Level WARN 'Read the documents before you share them: a name typed in a free text can stay.'
    }
    Write-IadLog -Level WARN 'Secrets are masked in their usual forms only: search the documents for a password or a key before you share them.'
    Write-IadLog -Level WARN 'The documents are not encrypted. They describe the configuration of a tenant: check where you keep them and who receives them.'
    $folder = Join-Path $DataRoot ('Documents\' + $Opened.Assessment.assessmentId)
    $files = foreach ($item in $models.Keys) {
        $name = Join-Path $folder ('{0}-{1}-{2}{3}{4}' -f (Get-IadSafeFileName -Name $assessment.collection.tenant.displayName), $item, $Language, $(if ($Detail -cne 'Standard' -and $item -ne 'Changes') { '-' + $Detail.ToLowerInvariant() } else { '' }), $(if ($Draft -and $item -eq 'Target') { '-draft' } else { '' }))
        if ($Anonymize) { $name += '-anonymized' }
        if ($item -eq 'Changes') { Save-IadExcelFile -Sheets $models[$item] -Title 'Intune' -Path "$name.xlsx"; "$name.xlsx"; continue }
        Save-IadWordFile -Document $models[$item] -Path "$name.docx"
        "$name.docx"
        if ($null -ne $models[$item].Appendix) { Save-IadWordFile -Document $models[$item].Appendix -Path "$name-appendices.docx"; "$name-appendices.docx" }
    }
    foreach ($file in $files) { Write-IadLog "Document written: $file" }
    return , [string[]]@($files)
}

function Get-IadModelText {
    # Every text of the documents, before they are written.
    param([Parameter(Mandatory = $true)][object[]]$Model)
    $text = [Text.StringBuilder]::new()
    foreach ($part in $Model) {
        if ($null -ne $part.PSObject.Properties['Blocks']) {
            foreach ($document in @($part, $part.Appendix)) {
                if ($null -eq $document) { continue }
                [void]$text.AppendLine($document.Title).AppendLine($document.Header)
                foreach ($block in $document.Blocks) { if ($block.Kind -ceq 'Table') { foreach ($row in $block.Rows) { foreach ($cell in $row) { [void]$text.AppendLine([string]$cell) } } } else { [void]$text.AppendLine($block.Text) } }
            }
        }
        else { foreach ($row in @($part.Rows)) { foreach ($cell in $row) { [void]$text.AppendLine([string]$cell) } } }
    }
    return $text.ToString()
}

Export-ModuleMember -Function 'Get-IadDataRoot', 'Write-IadOldFileNotice', 'Assert-IadProfileProtection', 'Invoke-IadTenantCollection', 'Invoke-IadCollectionAssessment', 'Export-IadDocument', 'Get-IadModelText'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAvhO/iD3PO8nJ6
# vbea6G2gt3V4tbgdclG7wq29UPxoAKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEINBVuwvQ09ZIrCY6nA3oZqI86tmdtoL6gu7K93y3BBIUMA0GCSqG
# SIb3DQEBAQUABIIBgKnJfsXhVXoMRiEydSXwu5YdCwn82f1WEfeCza+7zpF/kmDT
# MBcTswsHnNbYbvz/he521CLZvTPPSnZRp0yLk+n1MN295Ku2TRrDRfmKQKK8a6RC
# JPCheMIied6uZjjw79F4bJpT9OLDYi6pKUcLE9Pl3PSUhQxrD9pxtHFDErQEqVbx
# CC57X+43jan8FE0ooScFyBCo1y/gTSKzQJ99wa1lCcCJEvIDzdcHIxgvCtWgK0sw
# YtynDF8tdWUf5EjQ6tHS2NiM0FSySfUTIYLPoHzz7xxYHh3gBpVdr82vC4o1K0Bl
# zTUR1wLcDK+pSg3aD7YVOU6sTg606tdPRcK49LHOFesiiobnn4iRrIpQ5R8RlZft
# El0BH6Jy58RS5CfeenyPviU/YpvOOC+7uEGKR1Hmm37GA9MaunJcRI4bYC2RCGlm
# lXjcMh5mx2GsGCWhek6QFhXGdTL2hrMxYYMhCQYGUttyM/O06vJzSA35SzYsl5Ln
# ANefxZRyIj+4Gu0h36GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwOTE5
# MzZaMC8GCSqGSIb3DQEJBDEiBCAbg4IHGeToKPOJ+EfjwuC+PhFeS40dGkcinH9l
# FspfzDANBgkqhkiG9w0BAQEFAASCAgAUI2RmQB33aD5lr+dEF0E7M6GmgYwZqkW5
# 6qw5DEoQfFzOKjazckC0wkcLDEU64rlOTEByikHvpzL058rBXEy5MX/ufj51ap70
# 4agz/nmO1lTkisOwYdyWn+W9uhnwHCe95EVdHO4ucd9q5YOVuexgN0WLu3cQLMwe
# aDZDhTu7UKWs9YM9dEBTdpedH/tw+3gPFJX3aLGuQVa1nlxHwnH198upag+Rs3+w
# I4qj+zHEYLYr9ubuhKPDmTHCCP0BiEaAJIcWlKjqY+7GwJOIXSKgNpML2LCR+ul6
# n91Q3y0eJwPTJoic8wEOZSAkQG5QGpGDwlW2A0z8dxuUxJCMDqhYg9wllhhRCk7F
# y1LUr8jbGTYvXa62LH32ofHNvmnecvHPFoynETMdJeJzNOKUK8An1icCvkb4Idx9
# 3AFOAlK0RjPxc8qInT3VK3CtOjeQswbWCE3KiXg+vhR6Mq1VdU07JgFzOZGY4UB/
# BFripi8f/UMeWdKGxdhVrlN+cJPV9ogXK1izJKb91R9woRxzhii9DhTPKSwzedGl
# PqFIByQ8XNuumJc5Om/pEK/r4VKPOV41WR7rXOvuX1c8FjkLpkqURy5NfV+YeLYC
# +boTN0ClgvJ8DdwIYw7qBsVOFsuxtQZoSPi7Svf+8EvZFLZwMcTFRpF3VyBrbQHw
# tpYhTwyF6g==
# SIG # End signature block
