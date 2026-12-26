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
    pwsh -File .\SmartM365-IntuneAssessmentDesign.ps1 -Action Export -AssessmentPath <assessment> -Document AsIs,Target,Changes -Language fr

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][ValidateSet('Collect', 'ImportProfiles', 'Assess', 'Decide', 'AddException', 'RemoveException', 'Export', 'Verify', 'ListTypes', 'ListRules', 'ValidateRules')][string]$Action,
    # Collect: tenant profile of the configuration file. A production profile must always be written.
    [string]$Tenant = 'test',
    # Collect: types to read, all by default. With pwsh -File, write them with commas.
    [string[]]$Type,
    # ImportProfiles: file to copy the profiles from, and names of the profiles (all by default).
    [string]$Path,
    [string[]]$ProfileName,
    [string]$CollectionPath,
    [string]$AssessmentPath,
    # Assess: earlier assessment of the same tenant, whose decisions are kept.
    [string]$PreviousAssessmentPath,
    # Folder of the results. Default: %LOCALAPPDATA%\SmartM365\IntuneAssessmentDesign.
    [string]$OutputPath,
    # Decide: one or several ids, with commas. AddException, RemoveException: one id, or none for the whole rule.
    [string]$RecommendationId,
    [string]$RuleId,
    # AddException: last day of the exception, yyyy-MM-dd.
    [string]$ExpiresOn = '',
    [ValidateSet('Accepted', 'Rejected', 'Deferred')][string]$Decision,
    [string]$Reason = '',
    [string]$Author = $env:USERNAME,
    [string]$Owner = '',
    [string]$DueDate = '',
    # AsIs, Target, Changes. With pwsh -File, write them with commas.
    [string[]]$Document = @('AsIs', 'Changes'),
    [ValidateSet('en', 'fr')][string]$Language = 'en',
    [switch]$Draft,
    [Security.SecureString]$ArchivePassword,
    [string]$CertificateThumbprint,
    [ValidateSet('P1', 'P2', 'P3', 'P4')][string]$FailOnPriority
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

foreach ($name in 'Core', 'Catalog', 'Protection', 'Config', 'Graph', 'Tenant', 'Collect', 'Recommend', 'Decisions', 'Assessment', 'Document', 'Docx', 'Xlsx') {
    Import-Module (Join-Path $PSScriptRoot "SmartM365.IntuneAssessmentDesign.$name.psm1")
}

function Get-CliProtection {
    # Protection to open or write an archive. The password is asked when it was not given.
    param([string]$Path)
    if ($script:CliProtection) { return $script:CliProtection }
    if ($CertificateThumbprint) { $script:CliProtection = New-IadCertificateProtection -Thumbprint $CertificateThumbprint }
    elseif ($ArchivePassword) { $script:CliProtection = New-IadPasswordProtection -Password $ArchivePassword }
    elseif ($Path -and (Test-Path -LiteralPath $Path -PathType Leaf)) {
        # An archive protected by a certificate finds it alone.
        $header = Read-IadArchiveHeader -Path $Path
        if ($header.protection.kind -eq 'Password') { $script:CliProtection = New-IadPasswordProtection -Password (Read-Host -Prompt 'Archive password' -AsSecureString) }
        else { $script:CliProtection = New-IadCertificateProtection -Thumbprint $header.protection.thumbprint }
    }
    return $script:CliProtection
}

function Assert-CliValue {
    param([string]$Name, [string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { throw (New-IadException -Message "-$Name is required for -Action $Action.") }
}

$script:CliProtection = $null
$exitCode = 0
try {
    $dataRoot = if ($OutputPath) { $OutputPath } else { Join-Path $env:LOCALAPPDATA 'SmartM365\IntuneAssessmentDesign' }
    if ($Action -in 'Collect', 'Assess', 'Decide', 'AddException', 'RemoveException', 'Export', 'Verify') {
        $dataRoot = Assert-IadOutputFolder -Path $dataRoot
        [void](Initialize-IadLog -Directory (Join-Path $dataRoot 'Logs'))
        Write-IadLog ('{0} {1} - {2} - READ ONLY, {3}' -f (Get-IadToolInfo).ToolName, (Get-IadToolInfo).ToolVersion, $Action, $(if ($Action -eq 'Collect') { 'GET requests only' } else { 'offline' }))
    }
    switch ($Action) {
        'ListTypes' { (Get-IadCatalog).types | ForEach-Object { [pscustomobject]@{ Id = $_.id; Key = $_.key; Name = $_.displayName.$Language; Permission = ($_.readPermissions -join ', ') } } | Format-Table -AutoSize | Out-String -Width 200 | Write-Output }
        'ListRules' { (Get-IadRuleSet).Rules | ForEach-Object { [pscustomobject]@{ Id = $_.id; Version = $_.version; Severity = $_.severity; Origin = $_.origin; CheckedOn = $_.source.checkedOn; Title = $_.title.$Language } } | Format-Table -AutoSize | Out-String -Width 200 | Write-Output }
        'ValidateRules' { $rules = Get-IadRuleSet; Write-IadLog ('Rules valid: {0} rules, {1} facts, version {2}' -f $rules.Rules.Count, $rules.Facts.Count, $rules.Version) }
        'ImportProfiles' {
            Assert-CliValue -Name Path -Value $Path
            $copied = @(Import-IadTenantProfile -SourcePath $Path -Name @($ProfileName | ForEach-Object { $_ -split ',' } | Where-Object { $_ }))
            Write-IadLog ('{0} tenant profile(s) copied: {1}' -f $copied.Count, ($copied -join ', '))
        }
        'Collect' {
            $tenantProfile = Get-IadTenantProfile -Name $Tenant
            $protection = Get-CliProtection
            # Checked before the sign-in: a long read is never lost for a missing password.
            if ($null -eq $protection -and ($tenantProfile.RequireEncryption -or -not (Test-IadPlaintextAllowed -Tenant ([pscustomobject]@{ environment = $tenantProfile.Environment })))) { throw (New-IadException -ExitCode 5 -Message "The collection of the profile '$Tenant' must be encrypted: give -ArchivePassword or -CertificateThumbprint.") }
            $types = @($Type | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            Clear-IadGraphJournal
            try {
                $session = Connect-IadGraph -TenantProfile $tenantProfile -Scope (Get-IadReadPermission -TypeKey $types)
                $source = Read-IadTenantSource -TenantProfile $tenantProfile -TypeKey $types
            }
            finally {
                Disconnect-IadGraph
                $journal = Get-IadGraphJournal
                if ($journal.Count -gt 0) {
                    $journalFile = Join-Path $dataRoot ('Logs\Requests-{0:yyyyMMdd-HHmmss}.json' -f (Get-Date))
                    Save-IadJsonFile -Path $journalFile -InputObject $journal
                    Write-IadLog ('{0} requests sent to Microsoft Graph: {1}. List: {2}' -f $journal.Count, (@($journal | Group-Object method | ForEach-Object { "$($_.Name) $($_.Count)" }) -join ', '), $journalFile)
                }
            }
            $source | Add-Member -NotePropertyName identity -NotePropertyValue ([ordered]@{ authType = $session.AuthType; writeRights = $session.WriteRights; missingRights = $session.MissingRights })
            $target = Join-Path $dataRoot ('Collections\{0}-{1:yyyyMMdd-HHmmss}{2}' -f (Get-IadSafeFileName -Name $tenantProfile.Name), (Get-Date), $(if ($null -ne $protection) { '.iadenc' } else { '' }))
            [void][IO.Directory]::CreateDirectory((Split-Path $target -Parent))
            [void](New-IadCollection -Source $source -Path $target -Protection $protection)
            Write-IadLog "Collection written: $target"
            if (@($source.types | Where-Object state -In 'Denied', 'Failed').Count -gt 0) { $exitCode = 2 }
        }
        { $_ -in 'Verify', 'Assess' } {
            Assert-CliValue -Name CollectionPath -Value $CollectionPath
            $collection = Read-IadCollection -Path $CollectionPath -Protection (Get-CliProtection -Path $CollectionPath)
            Write-IadLog ('Collection {0}: {1} objects, tenant {2}' -f $collection.Manifest.collectionId, $collection.Objects.Count, $collection.Manifest.tenant.displayName)
            foreach ($problem in $collection.Problems) { Write-IadLog -Level WARN ('{0}: {1} {2} {3}' -f $problem.code, $problem.typeKey, $problem.name, $problem.detail) }
            if ($collection.Incomplete) { $exitCode = 2 }
            if ($Action -eq 'Verify') { break }

            $assessment = New-IadAssessment -Collection $collection -RuleSet (Get-IadRuleSet)
            $decisions = New-IadDecisionSet -AssessmentId $assessment.assessmentId
            $previousEncrypted = $false
            if ($PreviousAssessmentPath) {
                $previous = Read-IadAssessment -Path $PreviousAssessmentPath -Protection (Get-CliProtection -Path $PreviousAssessmentPath)
                $previousEncrypted = $previous.Encrypted
                $decisions = Copy-IadDecision -Assessment $assessment -Previous $previous.Assessment -PreviousDecisionSet $previous.Decisions
            }
            $protection = if ($collection.Encrypted -or $previousEncrypted -or $ArchivePassword -or $CertificateThumbprint) { Get-CliProtection -Path $CollectionPath } else { $null }
            $target = Join-Path $dataRoot ('Assessments\{0}{1}' -f $assessment.assessmentId, $(if ($null -ne $protection) { '.iadenc' } else { '' }))
            $saved = Save-IadAssessment -Assessment $assessment -DecisionSet $decisions -Path $target -Protection $protection
            foreach ($finding in $assessment.findings) { Write-IadLog ('{0}  {1}' -f $finding.ruleId, $finding.result) }
            foreach ($recommendation in $assessment.recommendations) { Write-IadLog ('{0}  {1}  {2}  {3}  {4}' -f $recommendation.priority, $recommendation.recommendationId, $recommendation.ruleId, $(if ($recommendation.objectName) { $recommendation.objectName } elseif ($recommendation.grouped) { '({0} objects)' -f @($recommendation.changes).Count } else { '(object to create)' }), (Get-IadDecisionState -Recommendation $recommendation -DecisionSet $decisions)) }
            $score = @(Get-IadScore -Assessment $assessment -DecisionSet $decisions)[0]
            Write-IadLog ('Score (Microsoft rules): {0}, {1} % not evaluated' -f $(if ($null -eq $score.score) { 'not enough data' } else { "$($score.score) %" }), $score.notEvaluatedPercent)
            Write-IadLog "Assessment written: $saved"
            if ($FailOnPriority) {
                $open = @($assessment.recommendations | Where-Object { $_.priority -le $FailOnPriority -and (Get-IadDecisionState -Recommendation $_ -DecisionSet $decisions) -in 'None', 'ToReview' })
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
        { $_ -in 'AddException', 'RemoveException' } {
            foreach ($name in 'AssessmentPath', 'RuleId') { Assert-CliValue -Name $name -Value (Get-Variable -Name $name -ValueOnly) }
            $protection = Get-CliProtection -Path $AssessmentPath
            $opened = Read-IadAssessment -Path $AssessmentPath -Protection $protection
            if ($Action -eq 'AddException') { [void](Set-IadException -Assessment $opened.Assessment -DecisionSet $opened.Decisions -RuleId $RuleId -RecommendationId $RecommendationId -Reason $Reason -Author $Author -ExpiresOn $ExpiresOn) }
            else { Remove-IadException -DecisionSet $opened.Decisions -RuleId $RuleId -RecommendationId $RecommendationId }
            [void](Save-IadAssessment -Assessment $opened.Assessment -DecisionSet $opened.Decisions -Path $opened.Path -Protection $(if ($opened.Encrypted) { $protection } else { $null }))
            Write-IadLog ('{0}: {1} {2}' -f $(if ($Action -eq 'AddException') { 'Exception recorded' } else { 'Exception removed' }), $RuleId, $RecommendationId)
        }
        'Export' {
            Assert-CliValue -Name AssessmentPath -Value $AssessmentPath
            $kinds = @($Document | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
            foreach ($kind in $kinds) { if ($kind -notin 'AsIs', 'Target', 'Changes') { throw (New-IadException -Message "Unknown document '$kind': use AsIs, Target or Changes.") } }
            $opened = Read-IadAssessment -Path $AssessmentPath -Protection (Get-CliProtection -Path $AssessmentPath)
            # Everything is built before the first file is written: a refusal leaves no partial result.
            $models = [ordered]@{}
            foreach ($kind in $kinds) {
                $models[$kind] = if ($kind -eq 'Changes') { New-IadChangeWorkbook -Assessment $opened.Assessment -DecisionSet $opened.Decisions -Language $Language } else { New-IadDesignDocument -Assessment $opened.Assessment -DecisionSet $opened.Decisions -Kind $kind -Language $Language -Draft:$Draft }
            }
            Write-IadLog -Level WARN 'The documents are not encrypted. They describe the configuration of a tenant: check where you keep them and who receives them.'
            $folder = Join-Path $dataRoot ('Documents\' + $opened.Assessment.assessmentId)
            foreach ($kind in $models.Keys) {
                $file = Join-Path $folder ('{0}-{1}-{2}{3}.{4}' -f (Get-IadSafeFileName -Name $opened.Assessment.collection.tenant.displayName), $kind, $Language, $(if ($Draft -and $kind -eq 'Target') { '-draft' } else { '' }), $(if ($kind -eq 'Changes') { 'xlsx' } else { 'docx' }))
                if ($kind -eq 'Changes') { Save-IadExcelFile -Sheets $models[$kind] -Title 'Intune' -Path $file } else { Save-IadWordFile -Document $models[$kind] -Path $file }
                Write-IadLog "Document written: $file"
            }
        }
    }
}
catch {
    $exitCode = if ($_.Exception.Data.Contains('IadExitCode')) { [int]$_.Exception.Data['IadExitCode'] } else { 1 }
    Write-IadLog -Level ERROR $_.Exception.Message
    Write-IadLog -Level ERROR -FileOnly $_.ScriptStackTrace
}
exit $exitCode
