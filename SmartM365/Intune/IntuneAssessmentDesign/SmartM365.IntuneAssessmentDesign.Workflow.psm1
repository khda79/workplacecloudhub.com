#Requires -Version 7.5
<#
.SYNOPSIS
    Steps shared by the command line and the window of Smart Intune Assessment & Design: read a
    tenant, assess a collection, write the documents. Both give the same result.

.VERSION
    0.5.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
Set-StrictMode -Version Latest
foreach ($name in 'Core', 'Catalog', 'Graph', 'Tenant', 'Collect', 'Decisions', 'Assessment', 'Document', 'Docx', 'Xlsx') {
    Import-Module (Join-Path $PSScriptRoot "SmartM365.IntuneAssessmentDesign.$name.psm1") -Scope Local
}

function Get-IadDataRoot { return (Join-Path $env:LOCALAPPDATA 'SmartM365\IntuneAssessmentDesign') }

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
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Opened, [Parameter(Mandatory = $true)][ValidateSet('AsIs', 'Target', 'Changes')][string[]]$Kind,
        [Parameter(Mandatory = $true)][ValidateSet('en', 'fr')][string]$Language, [switch]$Draft, [Parameter(Mandatory = $true)][string]$DataRoot
    )
    $models = [ordered]@{}
    foreach ($item in $Kind) {
        $models[$item] = if ($item -eq 'Changes') { New-IadChangeWorkbook -Assessment $Opened.Assessment -DecisionSet $Opened.Decisions -Language $Language } else { New-IadDesignDocument -Assessment $Opened.Assessment -DecisionSet $Opened.Decisions -Kind $item -Language $Language -Draft:$Draft }
    }
    Write-IadLog -Level WARN 'The documents are not encrypted. They describe the configuration of a tenant: check where you keep them and who receives them.'
    $folder = Join-Path $DataRoot ('Documents\' + $Opened.Assessment.assessmentId)
    $files = foreach ($item in $models.Keys) {
        $file = Join-Path $folder ('{0}-{1}-{2}{3}.{4}' -f (Get-IadSafeFileName -Name $Opened.Assessment.collection.tenant.displayName), $item, $Language, $(if ($Draft -and $item -eq 'Target') { '-draft' } else { '' }), $(if ($item -eq 'Changes') { 'xlsx' } else { 'docx' }))
        if ($item -eq 'Changes') { Save-IadExcelFile -Sheets $models[$item] -Title 'Intune' -Path $file } else { Save-IadWordFile -Document $models[$item] -Path $file }
        Write-IadLog "Document written: $file"
        $file
    }
    return , [string[]]@($files)
}

Export-ModuleMember -Function 'Get-IadDataRoot', 'Assert-IadProfileProtection', 'Invoke-IadTenantCollection', 'Invoke-IadCollectionAssessment', 'Export-IadDocument'
