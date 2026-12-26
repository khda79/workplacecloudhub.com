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
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][ValidateSet('Collect', 'Import', 'ImportProfiles', 'Assess', 'Decide', 'SetPriority', 'AddException', 'RemoveException', 'Export', 'ListAliases', 'Verify', 'ListTypes', 'ListRules', 'ValidateRules')][string]$Action,
    # Collect: tenant profile of the configuration file. A production profile must always be written.
    [string]$Tenant = 'test',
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
    # Folder of the results. Default: %LOCALAPPDATA%\SmartM365\IntuneAssessmentDesign.
    [string]$OutputPath,
    # Decide: one or several ids, with commas. AddException, RemoveException: one id, or none for the whole rule.
    [string]$RecommendationId,
    [string]$RuleId,
    # AddException: last day of the exception, yyyy-MM-dd.
    [string]$ExpiresOn = '',
    [ValidateSet('Accepted', 'Rejected', 'Deferred')][string]$Decision,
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
    [string]$CertificateThumbprint,
    [ValidateSet('P1', 'P2', 'P3', 'P4')][string]$FailOnPriority
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

foreach ($name in 'Core', 'Catalog', 'Protection', 'Config', 'Graph', 'Tenant', 'Collect', 'Recommend', 'Decisions', 'Assessment', 'Document', 'Workflow') {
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
        $header = if ($Action -eq 'Import') { Read-IadBackupHeader -Path $Path } else { Read-IadArchiveHeader -Path $Path }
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
    $dataRoot = if ($OutputPath) { $OutputPath } else { Get-IadDataRoot }
    if ($Action -in 'Collect', 'Import', 'Assess', 'Decide', 'SetPriority', 'AddException', 'RemoveException', 'Export', 'Verify') {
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
            $copied = @(Import-IadTenantProfile -SourcePath $Path -Name @($ProfileName | ForEach-Object { $_ -split ',' } | Where-Object { $_ }))
            Write-IadLog ('{0} tenant profile(s) copied: {1}' -f $copied.Count, ($copied -join ', '))
        }
        'Collect' {
            $tenantProfile = Get-IadTenantProfile -Name $Tenant
            $protection = Get-CliProtection
            Assert-IadProfileProtection -TenantProfile $tenantProfile -Protection $protection
            $types = @($Type | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            $result = Invoke-IadTenantCollection -TenantProfile $tenantProfile -TypeKey (Get-IadTypeSelection -TypeKey $types -IncludeEntra:$IncludeEntra) -Protection $protection -DataRoot $dataRoot
            if ($result.NotRead -gt 0) { $exitCode = 2 }
        }
        'Import' {
            Assert-CliValue -Name BackupPath -Value $BackupPath
            $module = Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.IbrSource.psm1'
            if (-not (Test-Path -LiteralPath $module)) { throw (New-IadException -Message 'The optional file that reads backups is not in the folder of the tool.') }
            Import-Module $module
            if ((Import-IadBackup -Path $BackupPath -Protection (Get-CliProtection -Path $BackupPath) -DataRoot $dataRoot).NotRead -gt 0) { $exitCode = 2 }
        }
        { $_ -in 'Verify', 'Assess' } {
            Assert-CliValue -Name CollectionPath -Value $CollectionPath
            $collection = Read-IadCollection -Path $CollectionPath -Protection (Get-CliProtection -Path $CollectionPath)
            Write-IadLog ('Collection {0}: {1} objects, tenant {2}' -f $collection.Manifest.collectionId, $collection.Objects.Count, $collection.Manifest.tenant.displayName)
            foreach ($problem in $collection.Problems) { Write-IadLog -Level WARN ('{0}: {1} {2} {3}' -f $problem.code, $problem.typeKey, $problem.name, $problem.detail) }
            if ($collection.Incomplete) { $exitCode = 2 }
            if ($Action -eq 'Verify') { break }

            $previous = if ($PreviousAssessmentPath) { Read-IadAssessment -Path $PreviousAssessmentPath -Protection (Get-CliProtection -Path $PreviousAssessmentPath) } else { $null }
            $protection = if ($collection.Encrypted -or ($null -ne $previous -and $previous.Encrypted) -or $ArchivePassword -or $CertificateThumbprint) { Get-CliProtection -Path $CollectionPath } else { $null }
            $saved = Invoke-IadCollectionAssessment -Collection $collection -Previous $previous -Protection $protection -DataRoot $dataRoot
            $assessment = $saved.Assessment; $decisions = $saved.Decisions
            $ranked = @(Get-IadRankedRecommendation -Assessment $assessment -DecisionSet $decisions)
            foreach ($finding in $assessment.findings) { Write-IadLog ('{0}  {1}' -f $finding.ruleId, $finding.result) }
            foreach ($recommendation in $ranked) { Write-IadLog ('{0}  {1}  {2}  {3}  {4}' -f $recommendation.priority, $recommendation.recommendationId, $recommendation.ruleId, $(if ($recommendation.objectName) { $recommendation.objectName } elseif ($recommendation.grouped) { '({0} objects)' -f @($recommendation.changes).Count } else { '(object to create)' }), (Get-IadDecisionState -Recommendation $recommendation -DecisionSet $decisions)) }
            $score = @(Get-IadScore -Assessment $assessment -DecisionSet $decisions)[0]
            Write-IadLog ('Score (Microsoft rules): {0}, {1} % not evaluated' -f $(if ($null -eq $score.score) { 'not enough data' } else { "$($score.score) %" }), $score.notEvaluatedPercent)
            if ($FailOnPriority) {
                $open = @($ranked | Where-Object { $_.priority -le $FailOnPriority -and (Get-IadDecisionState -Recommendation $_ -DecisionSet $decisions) -in 'None', 'ToReview' })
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
