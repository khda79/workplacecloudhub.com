#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    $assessment = New-TestAssessment (Get-TestSource) $TestDrive
    $set = New-IadDecisionSet $assessment.assessmentId
    function Get-Part { param([string]$File, [string]$Name) $zip = [IO.Compression.ZipFile]::OpenRead($File); try { $reader = [IO.StreamReader]::new($zip.GetEntry($Name).Open()); $reader.ReadToEnd() } finally { $zip.Dispose() } }
    function Get-DocumentText { param($Document) return (@($Document.Blocks | ForEach-Object { if ($_.Kind -eq 'Table') { $_.Columns; $_.Rows | ForEach-Object { $_ } } else { $_.Text } }) -join "`n") }
}

Describe 'As-is document' {
    It 'holds no finding, priority or decision (<_>)' -ForEach 'en', 'fr' {
        $text = Get-DocumentText (New-IadDesignDocument $assessment $set AsIs $_)
        $text | Should -Not -Match 'IAD-(CMP|SEC|SCR)-|\bP[1-4]\b|R-[0-9A-F]{12}|Noncompliant\b|Non conforme'
        $text | Should -Match 'WIN-ASR-Baseline'
    }
    It 'leaves the design intent to complete' { @((New-IadDesignDocument $assessment $set AsIs fr).Blocks | Where-Object { $_.Kind -eq 'Text' -and $_.Text -match 'Intention de conception' }).Count | Should -Be 9 }
    It 'lists what was not read' { Get-DocumentText (New-IadDesignDocument $assessment $set AsIs en) | Should -Match 'Settings Catalog policies\s+Not handled by this version' }
}

Describe 'Target document' {
    It 'is refused while a P1 or P2 has no decision, except as a draft' {
        { New-IadDesignDocument $assessment $set Target fr } | Should -Throw '*needs a decision*'
        (New-IadDesignDocument $assessment $set Target fr -Draft).Header | Should -Match 'BROUILLON'
    }
    It 'shows accepted changes, and rejected ones in the appendix only' {
        $copy = Copy-IadJsonValue $set
        foreach ($r in $assessment.recommendations) { if ($r.ruleId -eq 'IAD-SEC-003') { [void](Set-IadDecision $assessment $copy $r.recommendationId Accepted -Author Demo) } else { [void](Set-IadDecision $assessment $copy $r.recommendationId Rejected -Reason 'Demo reason' -Author Demo) } }
        $document = New-IadDesignDocument $assessment $copy Target en
        $document.Header | Should -Not -Match 'DRAFT'
        @($document.Blocks | Where-Object { $_.Kind -eq 'Table' -and $_.Columns -contains 'Target value' }).Count | Should -Be 1
        Get-DocumentText $document | Should -Match 'Demo reason'
    }
}

Describe 'Files' {
    It 'Word: every part is valid XML and strange names stay text' {
        $file = Join-Path $TestDrive 'a.docx'; Save-IadWordFile (New-IadDesignDocument $assessment $set AsIs fr) $file
        foreach ($part in '[Content_Types].xml', 'word/document.xml', 'word/styles.xml', 'word/settings.xml', 'word/header1.xml', 'word/footer1.xml', 'docProps/core.xml') { { [xml](Get-Part $file $part) } | Should -Not -Throw -Because $part }
        ([xml](Get-Part $file 'word/document.xml')).DocumentElement.InnerText | Should -Match ([regex]::Escape('Nom choisi pour tester <Excel> & "Word"'))
    }
    It 'Excel: 23 columns, filters, frozen rows, lists, no formula' {
        $file = Join-Path $TestDrive 'a.xlsx'; Save-IadExcelFile (New-IadChangeWorkbook $assessment $set fr) 'x' $file
        $raw = Get-Part $file 'xl/worksheets/sheet1.xml'; $sheet = [xml]$raw
        $sheet.worksheet.sheetData.row[1].c.Count | Should -Be 23
        $sheet.worksheet.sheetData.row.Count | Should -Be (2 + $assessment.recommendations.Count)
        $raw | Should -Match '<autoFilter '; $raw | Should -Match 'state="frozen"'; $sheet.worksheet.dataValidations.count | Should -Be 2
        foreach ($i in 1..4) { $part = Get-Part $file "xl/worksheets/sheet$i.xml"; $part | Should -Not -Match '<f>|<f '; $part | Should -Not -Match ' t="(?!inlineStr)' }
    }
    It 'Excel: a name that looks like a formula stays a text' {
        $file = Join-Path $TestDrive 'f.xlsx'
        Save-IadExcelFile @([pscustomobject]@{ Name = 'S'; Note = ''; Columns = @('A'); Widths = @(10); Rows = @(, @('=1+1'), @("+cmd|' /C calc'!A0"), @('_x0041_'), @("a$([char]0)b$([char]0xD800)")); Lists = @{}; Highlight = -1 }) 'x' $file
        $cells = @(([xml](Get-Part $file 'xl/worksheets/sheet1.xml')).worksheet.sheetData.row | Select-Object -Skip 2 | ForEach-Object { $_.c.is.t.InnerText })
        $cells | Should -Be @('=1+1', "+cmd|' /C calc'!A0", '_x005F_x0041_', 'ab')
    }
    It 'the Open XML SDK finds no error' -Skip:(-not $env:IAD_OPENXML_SDK) {
        $folder = Join-Path $TestDrive 'sdk'
        foreach ($language in 'en', 'fr') { Save-IadWordFile (New-IadDesignDocument $assessment $set AsIs $language) (Join-Path $folder "a-$language.docx"); Save-IadWordFile (New-IadDesignDocument $assessment $set Target $language -Draft) (Join-Path $folder "t-$language.docx"); Save-IadExcelFile (New-IadChangeWorkbook $assessment $set $language) 'x' (Join-Path $folder "c-$language.xlsx") }
        $output = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -File (Join-Path $PSScriptRoot 'SmartM365-IntuneAssessmentDesign-OfficeCheck.ps1') -Path $folder -SdkPath $env:IAD_OPENXML_SDK
        $LASTEXITCODE | Should -Be 0 -Because ($output -join "`n")
    }
}
