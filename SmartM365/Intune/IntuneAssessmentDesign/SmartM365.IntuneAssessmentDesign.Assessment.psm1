#Requires -Version 7.5
<#
.SYNOPSIS
    Assessment of Smart Intune Assessment & Design: runs the rules, saves and opens the result.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Catalog.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Protection.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Facts.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Rules.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Recommend.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Decisions.psm1') -Scope Local

function New-IadAssessment {
    <#
    .SYNOPSIS
        Applies every active rule to a collection. The result holds all the documents need: rules,
        configuration without secrets, coverage, findings and recommendations.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Collection, [Parameter(Mandatory = $true)]$RuleSet)
    $context = Get-IadFactContext -Collection $Collection -Facts $RuleSet.Facts
    $findings = @(foreach ($rule in $RuleSet.Rules) { Invoke-IadRule -Rule $rule -Context $context })
    $tenantId = Get-IadPropertyText -InputObject $Collection.Manifest -Path 'tenant.id'
    $recommendations = New-IadRecommendation -Findings $findings -Rules $RuleSet.Rules -TenantId $tenantId
    $catalog = Get-IadCatalog
    $coverage = foreach ($type in $catalog.types) {
        $state = $Collection.Types[$type.key]
        [ordered]@{ typeKey = $type.key; displayName = $type.displayName; state = $state.State; count = $state.Count; damaged = $state.Damaged; reason = $state.Reason; permission = ($type.readPermissions -join ', ') }
    }
    $assessment = [ordered]@{
        schemaVersion = (Get-IadToolInfo).AssessmentSchemaVersion; kind = 'IadAssessment'
        assessmentId = 'A-{0}-{1}' -f (Get-Date -Format 'yyyyMMddHHmmss'), [guid]::NewGuid().ToString('N').Substring(0, 6)
        createdAt = (Get-Date -Format 'yyyy-MM-ddTHH:mm:sszzz'); toolVersion = (Get-IadToolInfo).ToolVersion
        ruleSet = [ordered]@{ version = $RuleSet.Version; sha256 = $RuleSet.Sha256 }
        collection = [ordered]@{ id = $Collection.Manifest.collectionId; createdAt = $Collection.Manifest.createdAt; tenant = $Collection.Manifest.tenant; fictitious = $Collection.Fictitious; importedFrom = (Get-IadPropertyText -InputObject $Collection.Manifest -Path 'importedFrom'); incomplete = $Collection.Incomplete; platforms = $context.Platforms; platformsKnown = $context.PlatformsKnown }
        coverage = @($coverage); problems = @($Collection.Problems); findings = $findings; recommendations = $recommendations
        rules = @($RuleSet.Rules); configuration = @($context.Documents); conflicts = @($context.Conflicts)
    }
    # Same shape as an assessment read from a file.
    return (Copy-IadJsonValue -Value ([pscustomobject]$assessment))
}

function Save-IadAssessment {
    <#
    .SYNOPSIS
        Writes an assessment and its decisions, in two files of a folder or in an encrypted archive.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet, [Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection)
    if ($null -ne $Protection) {
        $files = [ordered]@{ 'assessment.json' = (ConvertTo-IadJson -InputObject $Assessment -Compress); 'decisions.json' = (ConvertTo-IadJson -InputObject $DecisionSet) }
        return (Protect-IadFileSet -Files $files -Protection $Protection -DestinationPath $Path -Metadata @{ kind = 'IadAssessment' }).Path
    }
    if (-not (Test-IadPlaintextAllowed -Tenant $Assessment.collection.tenant)) { throw (New-IadException -ExitCode 5 -Message 'A production assessment is always encrypted, and so is an assessment of an unknown environment: give a password or a certificate.') }
    $file = Join-Path $Path 'assessment.json'
    if (-not (Test-Path -LiteralPath $file)) { Save-IadJsonFile -Path $file -InputObject $Assessment }
    Save-IadJsonFile -Path (Join-Path $Path 'decisions.json') -InputObject $DecisionSet
    return $Path
}

function Read-IadAssessment {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection)
    if (-not (Test-Path -LiteralPath $Path)) { throw (New-IadException -ExitCode 4 -Message "Assessment not found: $Path") }
    $full = (Resolve-Path -LiteralPath $Path).ProviderPath
    $encrypted = Test-Path -LiteralPath $full -PathType Leaf
    $content = if ($encrypted) { Open-IadArchiveContent -Path $full -Protection $Protection } else { Get-IadFolderContent -Path $full }
    try {
        try { $assessment = Read-IadContentJson -Content $content -RelativePath 'assessment.json'; $decisions = Read-IadContentJson -Content $content -RelativePath 'decisions.json' }
        catch { throw (New-IadException -ExitCode 4 -Message ('The assessment is missing or damaged: ' + $_.Exception.Message)) }
        foreach ($part in @($assessment, 'IadAssessment', (Get-IadToolInfo).AssessmentSchemaVersion), @($decisions, 'IadDecisions', (Get-IadToolInfo).DecisionSchemaVersion)) {
            if ((Get-IadPropertyText -InputObject $part[0] -Path 'kind') -cne $part[1]) { throw (New-IadException -ExitCode 4 -Message 'This is not an assessment of this tool.') }
            if ((Get-IadPropertyText -InputObject $part[0] -Path 'schemaVersion') -ne [string]$part[2]) { throw (New-IadException -ExitCode 4 -Message 'The format of the assessment is not supported by this version of the tool.') }
        }
        # The id is used in folder names.
        if ([string]$assessment.assessmentId -cnotmatch '^A-\d{14}-[0-9a-f]{6}$') { throw (New-IadException -ExitCode 4 -Message 'The id of the assessment is not valid.') }
        if ($decisions.assessmentId -cne $assessment.assessmentId) { throw (New-IadException -ExitCode 4 -Message 'The decisions belong to another assessment.') }
        return [pscustomobject]@{ Assessment = $assessment; Decisions = $decisions; Encrypted = $encrypted; Path = $full }
    }
    finally { Close-IadCollectionContent -Content $content }
}

Export-ModuleMember -Function 'New-IadAssessment', 'Save-IadAssessment', 'Read-IadAssessment'
