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
foreach ($name in 'Core', 'Catalog', 'Graph', 'Tenant', 'Collect', 'Decisions', 'Assessment', 'Anonymize', 'Document', 'Docx', 'Xlsx') {
    Import-Module (Join-Path $PSScriptRoot "SmartM365.IntuneAssessmentDesign.$name.psm1") -Scope Local
}

function Get-IadDataRoot { return (Join-Path $env:LOCALAPPDATA 'SmartM365\IntuneAssessmentDesign') }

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
    param([Parameter(Mandatory = $true)]$TenantProfile, [AllowNull()][psobject]$Protection)
    if ($null -ne $Protection) { return }
    if ($TenantProfile.RequireEncryption -or -not (Test-IadPlaintextAllowed -Tenant ([pscustomobject]@{ environment = $TenantProfile.Environment }))) { throw (New-IadException -ExitCode 5 -Message "The collection of the profile '$($TenantProfile.Name)' must be encrypted: give a password (-ArchivePassword) or a certificate (-CertificateThumbprint).") }
}

function Invoke-IadTenantCollection {
    <#
    .SYNOPSIS
        Signs in, reads a tenant with GET requests only, signs out and writes the collection.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$TenantProfile, [AllowEmptyCollection()][string[]]$TypeKey = @(), [AllowNull()][psobject]$Protection, [Parameter(Mandatory = $true)][string]$DataRoot)
    Assert-IadProfileProtection -TenantProfile $TenantProfile -Protection $Protection
    Clear-IadGraphJournal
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
    $target = Join-Path $DataRoot ('Collections\{0}-{1:yyyyMMdd-HHmmss}{2}' -f (Get-IadSafeFileName -Name $TenantProfile.Name), (Get-Date), $(if ($null -ne $Protection) { '.iadenc' } else { '' }))
    [void][IO.Directory]::CreateDirectory((Split-Path $target -Parent))
    [void](New-IadCollection -Source $source -Path $target -Protection $Protection)
    Write-IadLog "Collection written: $target"
    return [pscustomobject]@{ Path = $target; WriteRights = @($session.WriteRights); MissingRights = @($session.MissingRights); NotRead = @($source.types | Where-Object state -In 'Denied', 'Failed').Count; Requests = $journal.Count }
}

function Invoke-IadCollectionAssessment {
    <#
    .SYNOPSIS
        Applies the rules to a collection, keeps the decisions of an earlier assessment, saves the result.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Collection, [AllowNull()]$Previous, [AllowNull()][psobject]$Protection, [Parameter(Mandatory = $true)][string]$DataRoot)
    if ($null -eq $Protection -and ($Collection.Encrypted -or ($null -ne $Previous -and $Previous.Encrypted))) { throw (New-IadException -ExitCode 5 -Message 'The source is encrypted: the assessment must be encrypted too.') }
    $assessment = New-IadAssessment -Collection $Collection -RuleSet (Get-IadRuleSet)
    $decisions = if ($null -ne $Previous) { Copy-IadDecision -Assessment $assessment -Previous $Previous.Assessment -PreviousDecisionSet $Previous.Decisions } else { New-IadDecisionSet -AssessmentId $assessment.assessmentId }
    $target = Join-Path $DataRoot ('Assessments\{0}{1}' -f $assessment.assessmentId, $(if ($null -ne $Protection) { '.iadenc' } else { '' }))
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
        if ($remaining.Count -gt 0) { Write-IadLog -Level WARN ('Names that can still be in the documents: {0}' -f ($remaining -join ', ')) }
        Write-IadLog -Level WARN 'Read the documents before you share them: a name typed in a free text can stay.'
    }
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
