#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Assessment & Design: compares an Intune configuration with Microsoft recommendations
    and writes the low-level design documents. Read only: nothing is ever changed in a tenant.

.DESCRIPTION
    Everything works offline, except Collect, which reads a tenant with GET requests only.

    Collect       reads a tenant and writes a collection
    ImportProfiles copies tenant profiles once from a configuration file that you choose
    Assess        reads a collection, applies the rules, writes an assessment
    Decide        records a decision (accept, reject, defer) for a recommendation
    SetPriority   replaces the calculated priority of a recommendation, with a reason
    ListQuestions lists what Intune cannot say, such as an antivirus of another vendor, with the possible answers
    Answer        records an answer: the results that depend on it change at once
    Export        writes the Word and Excel documents
    Verify        checks a collection
    ListTypes     lists the Intune types that are read
    ListRules     lists the rules
    ValidateRules checks the rules and the fact map

    Exit codes: 0 success, 1 error, 2 collection incomplete (the result is written), 3 sign-in, 4 collection,
    assessment or archive not usable, 5 refused for safety. With -FailOnPriority, 1 is returned when a
    recommendation of this priority or higher has no decision.

.EXAMPLE
    pwsh -File .\SmartM365-IntuneAssessmentDesign.ps1 -Action Collect -Tenant test

.EXAMPLE
    pwsh -File .\SmartM365-IntuneAssessmentDesign.ps1 -Action Assess -CollectionPath C:\Temp\Contoso

.EXAMPLE
    pwsh -File .\SmartM365-IntuneAssessmentDesign.ps1 -Action Decide -AssessmentPath <assessment> -RecommendationId <id> -Decision Deferred -Reason 'After the pilot'

.EXAMPLE
    pwsh -File .\SmartM365-IntuneAssessmentDesign.ps1 -Action Answer -AssessmentPath <assessment> -QuestionId windows.antivirus -Answer OtherProduct -Product 'Contoso Antivirus'

.EXAMPLE
    pwsh -File .\SmartM365-IntuneAssessmentDesign.ps1 -Action Export -AssessmentPath <assessment> -Document AsIs,Target,Changes -Language fr

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][ValidateSet('Collect', 'Import', 'ImportProfiles', 'Assess', 'Decide', 'SetPriority', 'AddException', 'RemoveException', 'ListQuestions', 'Answer', 'Export', 'ListAliases', 'Verify', 'ListTypes', 'ListRules', 'ValidateRules')][string]$Action,
    # Collect: tenant profile of the configuration file. A production profile must always be written.
    [string]$Tenant = 'test',
    # Collect: way to sign in, instead of the one of the profile. Interactive uses the application of the profile,
    # InteractiveMicrosoft the one of the Microsoft Graph PowerShell module.
    [ValidateSet('Certificate', 'Interactive', 'InteractiveMicrosoft')][string]$SignIn,
    # Collect: types to read, all by default. With pwsh -File, write them with commas.
    [string[]]$Type,
    # Collect: also reads Conditional Access and the automatic enrollment scope. Needs Policy.Read.All.
    [switch]$IncludeEntra,
    # ImportProfiles: file to copy the profiles from, and names of the profiles (all by default).
    [string]$Path,
    [string[]]$ProfileName,
    # Import, optional: folder or .ibrenc file of a backup of Smart Intune Backup & Recovery.
    [string]$BackupPath,
    [string]$CollectionPath,
    [string]$AssessmentPath,
    # Assess: earlier assessment of the same tenant, whose decisions are kept.
    [string]$PreviousAssessmentPath,
    # Folder of the results. Default: SmartM365\IntuneAssessmentDesign in your Documents folder.
    [string]$OutputPath,
    # Decide: one or several ids, with commas. AddException, RemoveException: one id, or none for the whole rule.
    [string]$RecommendationId,
    [string]$RuleId,
    # AddException: last day of the exception, yyyy-MM-dd.
    [string]$ExpiresOn = '',
    [ValidateSet('Accepted', 'Rejected', 'Deferred')][string]$Decision,
    # Answer: see ListQuestions. The product or tool is optional.
    [string]$QuestionId,
    [string]$Answer,
    [string]$Product = '',
    # SetPriority: the priority you choose, or Calculated to go back to the one of the tool.
    [ValidateSet('P1', 'P2', 'P3', 'P4', 'Calculated')][string]$Priority,
    [string]$Reason = '',
    [string]$Author = $env:USERNAME,
    [string]$Owner = '',
    [string]$DueDate = '',
    # AsIs, Target, Changes. With pwsh -File, write them with commas.
    [string[]]$Document = @('AsIs', 'Changes'),
    [ValidateSet('en', 'fr')][string]$Language = 'en',
    [switch]$Draft,
    # Export: Summary (one line for each object), Standard, Full (with ids and technical names).
    [ValidateSet('Summary', 'Standard', 'Full')][string]$Detail = 'Standard',
    # Export: replaces the names by aliases; AnonymizeTerm adds words to replace, with commas.
    [switch]$Anonymize,
    [string]$AnonymizeTerm = '',
    [Security.SecureString]$ArchivePassword,
    # Assess: password of the earlier assessment, when it is not the one of the collection.
    [Security.SecureString]$PreviousArchivePassword,
    [string]$CertificateThumbprint,
    # Collect, Import, Assess: writes readable files, also for production. The risks are shown and must be accepted:
    # type ACCEPT, or add -AcceptUnencryptedRisk in a script. The acceptance is written in the log and in the files.
    [switch]$NoEncryption,
    [switch]$AcceptUnencryptedRisk,
    [ValidateSet('P1', 'P2', 'P3', 'P4')][string]$FailOnPriority
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

foreach ($name in 'Core', 'Catalog', 'Protection', 'Config', 'Graph', 'Tenant', 'Collect', 'Recommend', 'Decisions', 'Questions', 'Assessment', 'Document', 'Workflow') {
    Import-Module (Join-Path $PSScriptRoot "Modules\SmartM365.IntuneAssessmentDesign.$name.psm1")
}

function Get-CliProtection {
    # Protection to open or write an archive. The password is asked when it was not given.
    param([string]$Path)
    if ($script:CliProtection) { return $script:CliProtection }
    if ($CertificateThumbprint) { $script:CliProtection = New-IadCertificateProtection -Thumbprint $CertificateThumbprint }
    elseif ($ArchivePassword) { $script:CliProtection = New-IadPasswordProtection -Password $ArchivePassword }
    elseif ($Path -and (Test-Path -LiteralPath $Path -PathType Leaf)) {
        # An archive protected by a certificate finds it alone.
        $header = if ($Action -eq 'Import') { Read-IadBackupHeader -Path $Path } else { Read-IadArchiveHeader -Path $Path }
        if ($header.protection.kind -eq 'Password') { $script:CliProtection = New-IadPasswordProtection -Password (Read-Host -Prompt 'Archive password' -AsSecureString) }
        else { $script:CliProtection = New-IadCertificateProtection -Thumbprint $header.protection.thumbprint }
    }
    return $script:CliProtection
}

function Get-CliPreviousProtection {
    # The earlier assessment can have another key than the collection.
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
    $header = Read-IadArchiveHeader -Path $Path
    if ($header.protection.kind -ne 'Password') { return (New-IadCertificateProtection -Thumbprint $header.protection.thumbprint) }
    if ($PreviousArchivePassword) { return (New-IadPasswordProtection -Password $PreviousArchivePassword) }
    if ($ArchivePassword) { return (New-IadPasswordProtection -Password $ArchivePassword) }
    return (New-IadPasswordProtection -Password (Read-Host -Prompt 'Password of the earlier assessment' -AsSecureString))
}

function Get-CliAcceptance {
    # Shows the risks of files without encryption. Anything but a clear yes is a refusal.
    if (-not $NoEncryption) { return $null }
    if ($Action -eq 'Collect' -and ($ArchivePassword -or $CertificateThumbprint)) { throw (New-IadException -ExitCode 5 -Message 'Choose: a password or a certificate, or -NoEncryption.') }
    Write-IadLog -ConsoleOnly -Level WARN 'The files will NOT be encrypted. Risks:'
    foreach ($risk in @(Get-IadPlaintextRisk -Path $dataRoot)) { Write-IadLog -ConsoleOnly -Level WARN ('- ' + $risk) }
    if (-not $AcceptUnencryptedRisk) {
        $reply = try { Read-Host -Prompt 'Type ACCEPT to accept these risks' } catch { '' }
        if ($reply -cne 'ACCEPT') { throw (New-IadException -ExitCode 5 -Message 'The risks were not accepted: nothing was written.') }
    }
    return (New-IadPlaintextAcceptance -Author $Author)
}

function Assert-CliValue {
    param([string]$Name, [string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { throw (New-IadException -Message "-$Name is required for -Action $Action.") }
}

$script:CliProtection = $null
$exitCode = 0
try {
    $dataRoot = if ($OutputPath) { $OutputPath } else { Get-IadDataRoot }
    if ($Action -in 'Collect', 'Import', 'Assess', 'Decide', 'SetPriority', 'AddException', 'RemoveException', 'Answer', 'Export', 'Verify') {
        $dataRoot = Assert-IadOutputFolder -Path $dataRoot
        [void](Initialize-IadLog -Directory (Join-Path $dataRoot 'Logs'))
        Write-IadLog ('{0} {1} - {2} - READ ONLY, {3}' -f (Get-IadToolInfo).ToolName, (Get-IadToolInfo).ToolVersion, $Action, $(if ($Action -eq 'Collect') { 'GET requests only' } else { 'offline' }))
        Write-IadOldFileNotice -DataRoot $dataRoot
    }
    switch ($Action) {
        'ListTypes' { (Get-IadCatalog).types | ForEach-Object { [pscustomobject]@{ Id = $_.id; Key = $_.key; Name = $_.displayName.$Language; Permission = ($_.readPermissions -join ', ') } } | Format-Table -AutoSize | Out-String -Width 200 | Write-Output }
        'ListRules' { (Get-IadRuleSet).Rules | ForEach-Object { [pscustomobject]@{ Id = $_.id; Version = $_.version; Severity = $_.severity; Origin = $_.origin; CheckedOn = $_.source.checkedOn; Title = $_.title.$Language } } | Format-Table -AutoSize | Out-String -Width 200 | Write-Output }
        'ValidateRules' { $rules = Get-IadRuleSet; Write-IadLog ('Rules valid: {0} rules, {1} facts, version {2}' -f $rules.Rules.Count, $rules.Facts.Count, $rules.Version) }
        'ImportProfiles' {
            Assert-CliValue -Name Path -Value $Path
            $copied = Import-IadTenantProfile -SourcePath $Path -Name @($ProfileName | ForEach-Object { $_ -split ',' } | Where-Object { $_ })
            Write-IadLog ('{0} tenant profile(s) copied: {1}' -f $copied.Count, ($copied -join ', '))
        }
        'Collect' {
            $tenantProfile = Get-IadSignInProfile -TenantProfile (Get-IadTenantProfile -Name $Tenant) -SignIn $SignIn
            $acceptance = Get-CliAcceptance
            $protection = if ($null -eq $acceptance) { Get-CliProtection } else { $null }
            Assert-IadProfileProtection -TenantProfile $tenantProfile -Protection $protection -PlaintextAcceptance $acceptance
            $types = @($Type | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            $result = Invoke-IadTenantCollection -TenantProfile $tenantProfile -TypeKey (Get-IadTypeSelection -TypeKey $types -IncludeEntra:$IncludeEntra) -Protection $protection -PlaintextAcceptance $acceptance -DataRoot $dataRoot
            if ($result.NotRead -gt 0 -or $result.GroupsNotRead) { $exitCode = 2 }
        }
        'Import' {
            Assert-CliValue -Name BackupPath -Value $BackupPath
            $module = Join-Path $PSScriptRoot 'Modules\SmartM365.IntuneAssessmentDesign.IbrSource.psm1'
            if (-not (Test-Path -LiteralPath $module)) { throw (New-IadException -Message 'The optional file that reads backups is not in the folder of the tool.') }
            Import-Module $module
            $acceptance = Get-CliAcceptance
            if ((Import-IadBackup -Path $BackupPath -Protection (Get-CliProtection -Path $BackupPath) -PlaintextAcceptance $acceptance -DataRoot $dataRoot).NotRead -gt 0) { $exitCode = 2 }
        }
        { $_ -in 'Verify', 'Assess' } {
            Assert-CliValue -Name CollectionPath -Value $CollectionPath
            $acceptance = if ($Action -eq 'Assess') { Get-CliAcceptance } else { $null }
            $collection = Read-IadCollection -Path $CollectionPath -Protection (Get-CliProtection -Path $CollectionPath)
            # The log is not encrypted: the names and the results are shown only, the log keeps counts.
            Write-IadLog ('Collection {0}: {1} objects, {2} problem(s)' -f $collection.Manifest.collectionId, $collection.Objects.Count, @($collection.Problems).Count)
            Write-IadLog -ConsoleOnly ('Tenant: {0}' -f $collection.Manifest.tenant.displayName)
            foreach ($problem in $collection.Problems) { Write-IadLog -ConsoleOnly -Level WARN ('{0}: {1} {2} {3}' -f $problem.code, $problem.typeKey, $problem.name, $problem.detail) }
            if ($collection.Incomplete) { $exitCode = 2 }
            if ($Action -eq 'Verify') { break }

            $previousProtection = if ($PreviousAssessmentPath) { Get-CliPreviousProtection -Path $PreviousAssessmentPath } else { $null }
            $previous = if ($PreviousAssessmentPath) { Read-IadAssessment -Path $PreviousAssessmentPath -Protection $previousProtection } else { $null }
            $protection = if ($collection.Encrypted -or ($null -ne $previous -and $previous.Encrypted) -or $ArchivePassword -or $CertificateThumbprint) { Get-CliProtection -Path $CollectionPath } else { $null }
            # A collection without encryption: the new assessment keeps the key of the earlier one.
            if ($null -eq $protection) { $protection = $previousProtection }
            $saved = Invoke-IadCollectionAssessment -Collection $collection -Previous $previous -Protection $protection -PlaintextAcceptance $acceptance -DataRoot $dataRoot
            $assessment = $saved.Assessment; $decisions = $saved.Decisions
            $ranked = @(Get-IadRankedRecommendation -Assessment $assessment -DecisionSet $decisions)
            foreach ($finding in $assessment.findings) { Write-IadLog -ConsoleOnly ('{0}  {1}' -f $finding.ruleId, $finding.result) }
            foreach ($recommendation in $ranked) { Write-IadLog -ConsoleOnly ('{0}  {1}  {2}  {3}  {4}' -f $recommendation.priority, $recommendation.recommendationId, $recommendation.ruleId, $(if ($recommendation.objectName) { $recommendation.objectName } elseif ($recommendation.grouped) { '({0} objects)' -f @($recommendation.changes).Count } else { '(object to create)' }), (Get-IadDecisionState -Recommendation $recommendation -DecisionSet $decisions)) }
            $score = @(Get-IadScore -Assessment $assessment -DecisionSet $decisions)[0]
            Write-IadLog ('{0} findings, {1} recommendations' -f @($assessment.findings).Count, $ranked.Count)
            Write-IadLog -ConsoleOnly ('Score (Microsoft rules): {0}, {1} % not evaluated' -f $(if ($null -eq $score.score) { 'not enough data' } else { "$($score.score) %" }), $score.notEvaluatedPercent)
            $questions = @(Get-IadQuestion -Assessment $assessment -DecisionSet $decisions | Where-Object Open)
            if ($questions.Count -gt 0) {
                Write-IadLog -Level WARN ('{0} question(s) to answer with -Action Answer: without an answer, what was not found in Intune stays a manual check.' -f $questions.Count)
                foreach ($item in $questions) { Write-IadLog -ConsoleOnly ('{0}: {1} Answers: {2}' -f $item.Id, $item.Question.text.en, ($item.Question.options.key -join ', ')) }
            }
            if ($FailOnPriority) {
                $open = @($ranked | Where-Object { $_.priority -le $FailOnPriority -and (Get-IadDecisionState -Recommendation $_ -DecisionSet $decisions) -in 'None', 'ToReview' })
                $waiting = @(Get-IadUnansweredRecommendation -Assessment $assessment | Where-Object { $_.priority -le $FailOnPriority -and (Get-IadDecisionState -Recommendation $_ -DecisionSet $decisions) -in 'None', 'ToReview' })
                if ($waiting.Count -gt 0) { Write-IadLog -Level ERROR ('{0} possible recommendation(s) of priority {1} or higher wait for the answer to a question.' -f $waiting.Count, $FailOnPriority); $exitCode = 1 }
                if ($open.Count -gt 0) { Write-IadLog -Level ERROR ('{0} recommendation(s) of priority {1} or higher without decision.' -f $open.Count, $FailOnPriority); $exitCode = 1 }
            }
        }
        'Decide' {
            foreach ($name in 'AssessmentPath', 'RecommendationId', 'Decision') { Assert-CliValue -Name $name -Value (Get-Variable -Name $name -ValueOnly) }
            $protection = Get-CliProtection -Path $AssessmentPath
            $opened = Read-IadAssessment -Path $AssessmentPath -Protection $protection
            $entries = @(foreach ($id in @($RecommendationId -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })) { Set-IadDecision -Assessment $opened.Assessment -DecisionSet $opened.Decisions -RecommendationId $id -Decision $Decision -Reason $Reason -Author $Author -Owner $Owner -DueDate $DueDate })
            [void](Save-IadAssessment -Assessment $opened.Assessment -DecisionSet $opened.Decisions -Path $opened.Path -Protection $(if ($opened.Encrypted) { $protection } else { $null }))
            foreach ($entry in $entries) { Write-IadLog ('Decision recorded: {0} {1} (nothing is applied to the tenant)' -f $entry.recommendationId, $entry.decision) }
        }
        'SetPriority' {
            foreach ($name in 'AssessmentPath', 'RecommendationId', 'Priority') { Assert-CliValue -Name $name -Value (Get-Variable -Name $name -ValueOnly) }
            $protection = Get-CliProtection -Path $AssessmentPath
            $opened = Read-IadAssessment -Path $AssessmentPath -Protection $protection
            Set-IadPriorityChoice -Assessment $opened.Assessment -DecisionSet $opened.Decisions -RecommendationId $RecommendationId -Priority $Priority -Reason $Reason -Author $Author
            [void](Save-IadAssessment -Assessment $opened.Assessment -DecisionSet $opened.Decisions -Path $opened.Path -Protection $(if ($opened.Encrypted) { $protection } else { $null }))
            Write-IadLog ('Priority recorded: {0} {1}' -f $RecommendationId, $Priority)
        }
        { $_ -in 'AddException', 'RemoveException' } {
            foreach ($name in 'AssessmentPath', 'RuleId') { Assert-CliValue -Name $name -Value (Get-Variable -Name $name -ValueOnly) }
            $protection = Get-CliProtection -Path $AssessmentPath
            $opened = Read-IadAssessment -Path $AssessmentPath -Protection $protection
            if ($Action -eq 'AddException') { [void](Set-IadException -Assessment $opened.Assessment -DecisionSet $opened.Decisions -RuleId $RuleId -RecommendationId $RecommendationId -Reason $Reason -Author $Author -ExpiresOn $ExpiresOn) }
            else { Remove-IadException -DecisionSet $opened.Decisions -RuleId $RuleId -RecommendationId $RecommendationId }
            [void](Save-IadAssessment -Assessment $opened.Assessment -DecisionSet $opened.Decisions -Path $opened.Path -Protection $(if ($opened.Encrypted) { $protection } else { $null }))
            Write-IadLog ('{0}: {1} {2}' -f $(if ($Action -eq 'AddException') { 'Exception recorded' } else { 'Exception removed' }), $RuleId, $RecommendationId)
        }
        'ListQuestions' {
            Assert-CliValue -Name AssessmentPath -Value $AssessmentPath
            $opened = Read-IadAssessment -Path $AssessmentPath -Protection (Get-CliProtection -Path $AssessmentPath)
            foreach ($item in @(Get-IadQuestion -Assessment $opened.Assessment -DecisionSet $opened.Decisions)) {
                '{0}: {1}' -f $item.Id, $item.Question.text.$Language
                foreach ($option in @($item.Question.options)) { '  {0} {1}: {2}' -f $(if ($null -ne $item.Option -and $item.Option.key -ceq $option.key) { '*' } else { ' ' }), $option.key, $option.label.$Language }
            }
        }
        'Answer' {
            foreach ($name in 'AssessmentPath', 'QuestionId', 'Answer') { Assert-CliValue -Name $name -Value (Get-Variable -Name $name -ValueOnly) }
            $protection = Get-CliProtection -Path $AssessmentPath
            $opened = Read-IadAssessment -Path $AssessmentPath -Protection $protection
            $entry = Set-IadAnswer -Assessment $opened.Assessment -DecisionSet $opened.Decisions -QuestionId $QuestionId -Answer $Answer -Product $Product -Author $Author
            [void](Save-IadAssessment -Assessment (Get-IadAnsweredAssessment -Assessment $opened.Assessment -DecisionSet $opened.Decisions) -DecisionSet $opened.Decisions -Path $opened.Path -Protection $(if ($opened.Encrypted) { $protection } else { $null }))
            Write-IadLog ('Answer recorded: {0} {1}' -f $entry.questionId, $entry.answer)
        }
        'Export' {
            Assert-CliValue -Name AssessmentPath -Value $AssessmentPath
            $kinds = @($Document | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
            foreach ($kind in $kinds) { if ($kind -notin 'AsIs', 'Target', 'Changes') { throw (New-IadException -Message "Unknown document '$kind': use AsIs, Target or Changes.") } }
            $protection = Get-CliProtection -Path $AssessmentPath
            $opened = Read-IadAssessment -Path $AssessmentPath -Protection $protection
            [void](Export-IadDocument -Opened $opened -Kind $kinds -Language $Language -Draft:$Draft -DataRoot $dataRoot -Detail $Detail -Anonymize:$Anonymize -Term @($AnonymizeTerm -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) -Protection $protection)
        }
        'ListAliases' {
            Assert-CliValue -Name AssessmentPath -Value $AssessmentPath
            $opened = Read-IadAssessment -Path $AssessmentPath -Protection (Get-CliProtection -Path $AssessmentPath)
            @(Get-IadObjectPropertyOrDefault $opened.Decisions 'aliases' @()) | ForEach-Object { [pscustomobject]@{ Alias = $_.alias; Value = $_.value } } | Format-Table -AutoSize -Wrap | Out-String -Width 200 | Write-Output
        }
    }
}
catch {
    $exitCode = if ($_.Exception.Data.Contains('IadExitCode')) { [int]$_.Exception.Data['IadExitCode'] } else { 1 }
    Write-IadLog -Level ERROR $_.Exception.Message
    Write-IadLog -Level ERROR -FileOnly $_.ScriptStackTrace
}
exit $exitCode

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBWKjQcj8bOHN4p
# FF8KdfVidfDwrM9M+fyH78cxkSv3pKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDSOaEN0Ick3QtU+N/G3+mBR2xSniuDWFJQEG1DHZAYRMA0GCSqG
# SIb3DQEBAQUABIIBgAKXNnugvE077SnAvd39RyXGW07g/BFNeBNgkqkvvusBgJb8
# aE1wGPxHHo++G1J5uSspXhl+wcoS9NiXtKPtGzEzYoVfjCMdD7v3KbaOKaf4yWwN
# 65U7dpuHxG8UFofErLjbORvTNzIphd8yVbMfCTz3p96mzEnw1n1x/ok8n1QZCA+D
# ok/+EDijizimMXJBCq7PxscLLvk/6Edit9lW65ZaJJu+VJ5/BeDH0dOhyyscPxNX
# 43RHP7J6ez2x7yZIsq7JuSH1jFk39B4ytRZWbE6/kY+uxVsCRvNlhW+QjHwhL4+W
# 5z4lI0G3Q55AHnbHjbivGjLoGEeK3UFGka/nuae0BcoR8TlzgFKgOLD8FNfWFDD1
# h2E5wpdBU2AVW/1NEvoxjVeF1uCS+HukstG7B4fYCo7O7GT78Jz68spJqh+o9DUZ
# aNNOYvnR7us3orD9p6HiJJo6O4lPblQx6IYs1fFC7XKbwxAPj/6Y9LesPZaheWJ7
# v5eycBINhMNg0akiT6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxMDQy
# NDRaMC8GCSqGSIb3DQEJBDEiBCDocbE6bfJ3Hx/h9SokfrKg4G4Hsz5DIhYfta+g
# iJxNyTANBgkqhkiG9w0BAQEFAASCAgBrISvt50iDsIh7C2rRr5Isd12vDZat7gcd
# D/mceyP4iWzJSVsTezmZ2GbkXAr3AzQ1QhLTkwQfN7Ax6NjcbckQ69cWQepMDyfV
# HOuzzTH+rlIfj5BdFAI9cyzlUpk7NC2G9HSUqhJjM1JtGzgCJRt32ZX7AUzLgS7R
# x29lAg4Lyutxcruel0KGELjExNwrm5Yfbj9xzJ6kCgrulXnePasNYZdeTiKD33kb
# HRCXEIU6Z3CyMIQ9EyLtGLWB+iU9XPB9bFIssmKlfFiLP2f8risFB1rZ3KHAqZ3w
# uGZTtdCJFFjPU0IF7V5/IJNkQf+BnoJTLW8gMHf+thgNvxIVQOOYdXmzW+uOUl+7
# r4+prLEcf82wpwNzbJg6KBubDhqSfmQcNHahprGVBrtAxWEhZcrBgRDmKSSt8D6p
# +aV81IJXuFG+0KvanR+DT9Mq7OWO6Jqcz22bCMV986+kYyr1vNX7I5Vt+pnEbVKu
# 2aZM8o08rx1tM2f6WzJpC35p3wVq+BqK2mLLJB3enx4ZNa7uYYxNJEsSXTQZ+w97
# yDd9lohVJUlQRRv5nrysOhzPRUxKapDqPnq/dah9FJ823ktiz6Dcrb/7dLDGsdro
# GZkn3N9sdxj3/o3+EeixA/z5UgMI6IkUG8b9WAcZtCQztjfQlV4plv8JARFEkz5c
# g5yjwwPcQw==
# SIG # End signature block
