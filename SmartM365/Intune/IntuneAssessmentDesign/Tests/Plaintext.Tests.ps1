#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    $root = Split-Path $PSScriptRoot -Parent
    foreach ($name in 'Core', 'Protection', 'Collect', 'Assessment', 'Decisions', 'Anonymize', 'Workflow') { Import-Module (Join-Path $root "Modules\SmartM365.IntuneAssessmentDesign.$name.psm1") }
    $password = [Security.SecureString]::new(); foreach ($letter in [guid]::NewGuid().ToString().ToCharArray()) { $password.AppendChar($letter) }
    $key = New-IadPasswordProtection -Password $password
    $source = Get-TestSource; $source.tenant.environment = 'Production'
    $encrypted = Join-Path $TestDrive 'prod.iadenc'; [void](New-IadCollection -Source $source -Path $encrypted -Protection $key)
    $accept = New-IadPlaintextAcceptance -Author 'Zyxw Person'
    function Get-Code { param([scriptblock]$Do) try { & $Do | Out-Null; 0 } catch { $_.Exception.Data['IadExitCode'] } }
    function Invoke-App { $text = '' | & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -File (Join-Path $root 'SmartM365-IntuneAssessmentDesign.ps1') @args 2>&1 | Out-String; [pscustomobject]@{ Code = $LASTEXITCODE; Text = $text } }
}

Describe 'Files without encryption' {
    It 'an empty or partial acceptance is not an acceptance' {
        foreach ($value in $null, @{}, @{ acceptedBy = 'A' }, @{ acceptedAt = '2026-12-27' }, @{ acceptedBy = ''; acceptedAt = '2026-12-27' }) { Test-IadPlaintextAllowed ([pscustomobject]@{ environment = 'Production'; plaintextAcceptance = $(if ($null -ne $value) { [pscustomobject]$value }) }) | Should -BeFalse }
        Test-IadPlaintextAllowed ([pscustomobject]@{ environment = 'Production'; plaintextAcceptance = $accept }) | Should -BeTrue
        Get-Code { New-IadPlaintextAcceptance -Author ' ' } | Should -Be 5
    }
    It 'a production profile is refused before the sign-in, except after acceptance' {
        $tenant = [pscustomobject]@{ Name = 'prod'; Environment = 'Production'; RequireEncryption = $true }
        Get-Code { Assert-IadProfileProtection -TenantProfile $tenant -Protection $null } | Should -Be 5
        Get-Code { Assert-IadProfileProtection -TenantProfile $tenant -Protection $null -PlaintextAcceptance $accept } | Should -Be 0
    }
    It 'an encrypted production collection gives a readable assessment only after acceptance, which is kept in the file' {
        $collection = Read-IadCollection -Path $encrypted -Protection $key
        Get-Code { Invoke-IadCollectionAssessment -Collection $collection -Previous $null -Protection $null -DataRoot $TestDrive } | Should -Be 5
        $saved = Invoke-IadCollectionAssessment -Collection $collection -Previous $null -Protection $key -PlaintextAcceptance $accept -DataRoot $TestDrive
        $saved.Encrypted | Should -BeFalse
        $opened = Read-IadAssessment -Path $saved.Path -Protection $null
        $opened.Assessment.collection.tenant.plaintextAcceptance.acceptedBy | Should -Be 'Zyxw Person'
        [void](Save-IadAssessment $opened.Assessment $opened.Decisions $opened.Path $null)
        # The next assessment with a key does not keep it.
        $next = Invoke-IadCollectionAssessment -Collection $collection -Previous $opened -Protection $key -DataRoot $TestDrive
        $next.Encrypted | Should -BeTrue; $next.Assessment.collection.tenant.PSObject.Properties['plaintextAcceptance'] | Should -BeNullOrEmpty
        ConvertTo-IadJson (New-IadAnonymousCopy $opened.Assessment $opened.Decisions).Assessment | Should -Not -Match 'Zyxw'
    }
    It 'the command shows the risks and writes nothing without a clear yes' {
        $folder = Join-Path $TestDrive 'plain'; [void](New-IadCollection -Source (Get-TestSource) -Path $folder)
        $out = Join-Path $TestDrive 'cli'
        $refused = Invoke-App -Action Assess -CollectionPath $folder -OutputPath $out -NoEncryption
        $refused.Code | Should -Be 5; $refused.Text | Should -Match 'Anyone who can open the folder'; Test-Path (Join-Path $out 'Assessments') | Should -BeFalse
        $accepted = Invoke-App -Action Assess -CollectionPath $folder -OutputPath $out -NoEncryption -AcceptUnencryptedRisk -Author Demo
        $accepted.Code | Should -BeIn 0, 2; $accepted.Text | Should -Match 'accepted by Demo'
        (Get-Content (Join-Path $out 'Logs\*.log') -Raw) -join '' | Should -Match 'accepted by Demo'
    }
}

Describe 'Folder of the results' {
    It 'is in the Documents folder by default' { Get-IadDataRoot | Should -Be (Join-Path ([Environment]::GetFolderPath('MyDocuments', 'DoNotVerify')) 'SmartM365\IntuneAssessmentDesign') }
    It 'says when the folder leaves the computer' {
        foreach ($path in 'C:\Users\a\OneDrive\Documents\x', 'C:\Users\a\OneDrive - Contoso\x') { @(Get-IadFolderNotice -Path $path) -join '' | Should -Match 'OneDrive'; @(Get-IadPlaintextRisk -Path $path) -join '' | Should -Match 'cloud' }
        @(Get-IadFolderNotice -Path '\\server\share\x') -join '' | Should -Match 'network share'
        @(Get-IadFolderNotice -Path 'C:\Data\OneDriveNotes\x').Count | Should -Be 0
    }
}
