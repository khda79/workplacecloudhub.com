#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    function New-Folder { $path = Join-Path $TestDrive ([guid]::NewGuid().ToString('N')); [void](New-IadCollection -Source (Get-TestSource) -Path $path); return $path }
    function Edit-Manifest { param([string]$Path, [scriptblock]$Change) $file = Join-Path $Path 'manifest.json'; $m = Read-IadJsonFile $file; & $Change $m; Save-IadJsonFile $file $m }
    $ruleSet = Get-IadRuleSet
    # Fixed fictitious password, lowest number of iterations: tests only.
    $password = ConvertTo-SecureString 'Fictitious-Password-1' -AsPlainText -Force # secret-scan:allow
    $protection = New-IadPasswordProtection -Password $password -Iterations 100000
}

Describe 'Folder collection' {
    It 'is read without problem' { $c = Read-IadCollection (New-Folder); $c.Problems.Count | Should -Be 0; $c.Incomplete | Should -BeFalse; $c.Objects.Count | Should -Be 12 }
    It 'reports a <Case> object and never gives Compliant for its type' -ForEach @(
        @{ Case = 'changed'; Break = { param($f) Add-Content $f ' ' } }
        @{ Case = 'missing'; Break = { param($f) Remove-Item $f } }
        @{ Case = 'truncated'; Break = { param($f) Set-Content $f '{ "iad":' } }
    ) {
        $path = New-Folder
        & $Break (Get-ChildItem (Join-Path $path 'items\EndpointSecurityPolicy') -Filter 'HYPERLINK*' | Select-Object -First 1 -Expand FullName -ErrorAction Stop)
        $c = Read-IadCollection $path
        $c.Incomplete | Should -BeTrue; $c.Problems.code | Should -Contain 'DamagedObject'; $c.Objects.Count | Should -Be 11
        (Get-TestResult (New-IadAssessment $c $ruleSet) 'IAD-SEC-004').result | Should -Be 'NotEvaluated'
    }
    It 'reports a type missing from the manifest' {
        $path = New-Folder; Edit-Manifest $path { param($m) $m.types = @($m.types | Where-Object key -NE 'PowerShellScript'); $m.items = @($m.items | Where-Object typeKey -NE 'PowerShellScript') }
        $c = Read-IadCollection $path
        $c.Problems.code | Should -Contain 'TypeMissing'; (Get-TestResult (New-IadAssessment $c $ruleSet) 'IAD-SCR-001').result | Should -Be 'NotEvaluated'
    }
    It 'reports an object removed from the list' { $path = New-Folder; Edit-Manifest $path { param($m) $m.items = @($m.items | Select-Object -SkipLast 1) }; $c = Read-IadCollection $path; $c.Problems.code | Should -Contain 'CountMismatch'; (Get-TestResult (New-IadAssessment $c $ruleSet) 'IAD-SCR-001').result | Should -Be 'NotEvaluated' }
    It 'an empty type holding objects is not trusted' { $path = New-Folder; Edit-Manifest $path { param($m) ($m.types | Where-Object key -EQ 'EndpointSecurityPolicy').state = 'Empty' }; (Read-IadCollection $path).Incomplete | Should -BeTrue }
    It 'reports a policy without its settings' { $s = Get-TestSource; (Get-TestType $s 'EndpointSecurityPolicy').objects[2].PSObject.Properties.Remove('settings'); (New-TestCollection $s $TestDrive).Problems.detail | Should -Contain "list 'settings' missing" }
    It 'reports damaged groups and a file not listed' { $path = New-Folder; Add-Content (Join-Path $path 'groups.json') ' '; Set-Content (Join-Path $path 'other.txt') 'x'; $c = Read-IadCollection $path; $c.Problems.code | Should -Contain 'DamagedGroups'; $c.Problems.code | Should -Contain 'UnlistedFile' }
    It 'never reads a file outside the collection' { $path = New-Folder; Set-Content (Join-Path $TestDrive 'outside.json') '{}'; Edit-Manifest $path { param($m) $m.items[0].file = '../outside.json' }; (Read-IadCollection $path).Problems.detail | Should -Contain 'file missing' }
    It 'refuses <Case> with exit code 4' -ForEach @(
        @{ Case = 'a newer format'; Change = { param($m) $m.schemaVersion = 99 } }, @{ Case = 'an old invalid format'; Change = { param($m) $m.schemaVersion = 0 } }
        @{ Case = 'another kind of file'; Change = { param($m) $m.kind = 'Other' } }, @{ Case = 'a manifest without items'; Change = { param($m) $m.PSObject.Properties.Remove('items') } }
    ) { $path = New-Folder; Edit-Manifest $path $Change; $e = $null; try { [void](Read-IadCollection $path) } catch { $e = $_ }; $e.Exception.Data['IadExitCode'] | Should -Be 4 }
    It 'refuses a folder that is not a collection' { $path = Join-Path $TestDrive 'empty'; [void](New-Item $path -ItemType Directory); { Read-IadCollection $path } | Should -Throw '*manifest.json*' }
}

Describe 'Encrypted collection' {
    BeforeAll { $archive = Join-Path $TestDrive 'c.iadenc'; [void](New-IadCollection -Source (Get-TestSource) -Path $archive -Protection $protection) }
    It 'gives the same objects, and writes no plaintext' {
        $c = Read-IadCollection $archive $protection
        $c.Encrypted | Should -BeTrue; $c.Objects.Count | Should -Be 12; $c.Problems.Count | Should -Be 0
        @(Get-ChildItem $TestDrive -Recurse -File | Where-Object Name -Match '\.(tmp|partial|zip)$').Count | Should -Be 0
        [Text.Encoding]::UTF8.GetString([IO.File]::ReadAllBytes($archive)) | Should -Not -Match 'Contoso|WIN-ASR'
    }
    It 'refuses a wrong password' { $wrong = New-IadPasswordProtection -Password (ConvertTo-SecureString 'Fictitious-Password-2' -AsPlainText -Force) -Iterations 100000; { Read-IadCollection $archive $wrong } | Should -Throw } # secret-scan:allow
    It 'refuses a changed byte' { $bad = Join-Path $TestDrive 'bad.iadenc'; $b = [IO.File]::ReadAllBytes($archive); $b[$b.Length - 40] = $b[$b.Length - 40] -bxor 1; [IO.File]::WriteAllBytes($bad, $b); { Read-IadCollection $bad $protection } | Should -Throw }
    It 'refuses a cut archive' { $bad = Join-Path $TestDrive 'cut.iadenc'; $b = [IO.File]::ReadAllBytes($archive); [IO.File]::WriteAllBytes($bad, $b[0..($b.Length - 200)]); { Read-IadCollection $bad $protection } | Should -Throw }
    It 'refuses the archive of another tool' { $bad = Join-Path $TestDrive 'ibr.iadenc'; $b = [IO.File]::ReadAllBytes($archive); $b[1] = 66; $b[2] = 82; [IO.File]::WriteAllBytes($bad, $b); { Read-IadCollection $bad $protection } | Should -Throw }
    It 'works with a certificate' {
        $rsa = [Security.Cryptography.RSA]::Create(2048)
        $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=Fictitious', $rsa, 'SHA256', [Security.Cryptography.RSASignaturePadding]::Pkcs1)
        $certificate = New-IadCertificateProtection -Certificate $request.CreateSelfSigned([DateTimeOffset]::Now.AddDays(-1), [DateTimeOffset]::Now.AddDays(1))
        (New-TestCollection (Get-TestSource) $TestDrive $certificate).Objects.Count | Should -Be 12
    }
    It 'is required for production' { $s = Get-TestSource; $s.tenant.environment = 'Production'; $e = $null; try { [void](New-IadCollection -Source $s -Path (Join-Path $TestDrive 'p')) } catch { $e = $_ }; $e.Exception.Data['IadExitCode'] | Should -Be 5; (New-TestCollection $s $TestDrive $protection).Encrypted | Should -BeTrue }
}

Describe 'Assessment file' {
    BeforeAll { $assessment = New-TestAssessment (Get-TestSource) $TestDrive; $set = New-IadDecisionSet $assessment.assessmentId }
    It 'is read back from a folder and from an archive' {
        foreach ($p in $null, $protection) { $path = Join-Path $TestDrive ('a' + [bool]$p + $(if ($p) { '.iadenc' })); [void](Save-IadAssessment $assessment $set $path $p); (Read-IadAssessment $path $p).Assessment.recommendations.Count | Should -Be $assessment.recommendations.Count }
    }
    It 'refuses a production assessment in clear' { $copy = Copy-IadJsonValue $assessment; $copy.collection.tenant.environment = 'Production'; { Save-IadAssessment $copy $set (Join-Path $TestDrive 'prod') $null } | Should -Throw '*always encrypted*' }
    It 'refuses a clear file when the environment is <_>' -ForEach 'production', 'Unknown', '' {
        $copy = Copy-IadJsonValue $assessment; $copy.collection.tenant.environment = $_; { Save-IadAssessment $copy $set (Join-Path $TestDrive 'u') $null } | Should -Throw '*always encrypted*'
        $s = Get-TestSource; $s.tenant.environment = $_; { New-IadCollection -Source $s -Path (Join-Path $TestDrive 'u2') } | Should -Throw '*always encrypted*'
    }
    It 'refuses an id that could change the folder' { $copy = Copy-IadJsonValue $assessment; $copy.assessmentId = '..\..\x'; $path = Join-Path $TestDrive 'id'; [void](Save-IadAssessment $copy (New-IadDecisionSet '..\..\x') $path $null); { Read-IadAssessment $path } | Should -Throw '*id of the assessment*' }
    It 'refuses the decisions of another assessment' { $path = Join-Path $TestDrive 'mix'; [void](Save-IadAssessment $assessment (New-IadDecisionSet 'A-other') $path $null); { Read-IadAssessment $path } | Should -Throw '*another assessment*' }
    It 'refuses a collection' { { Read-IadAssessment (New-Folder) } | Should -Throw }
}
