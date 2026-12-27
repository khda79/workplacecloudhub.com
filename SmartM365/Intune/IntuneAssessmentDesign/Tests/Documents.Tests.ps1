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
        $text | Should -Not -MatchExactly 'IAD-(CMP|SEC|SCR)-|\bP[1-4]\b|R-[0-9A-F]{12}|Noncompliant\b|Non conforme'
        $text | Should -Match 'WIN-ASR-Baseline'
    }
    It 'asks for the design intent once for each object, in one table' {
        $blocks = @((New-IadDesignDocument $assessment $set AsIs fr).Blocks)
        @($blocks | Where-Object { $_.Kind -eq 'Text' -and $_.Text -match 'Intention de conception' }).Count | Should -Be 0
        $table = @($blocks | Where-Object { $_.Kind -eq 'Table' -and $_.Columns -contains 'Intention de conception' })
        $table.Count | Should -Be 1
        $table[0].Rows.Count | Should -Be 9
    }
    It 'lists what was not read' { Get-DocumentText (New-IadDesignDocument $assessment $set AsIs en) | Should -Match 'Settings Catalog policies\s+Not requested' }
}

Describe 'Content of the as-is document' {
    BeforeAll {
        function New-Document {
            # Contoso document after a change of its source.
            param([scriptblock]$Change, [string]$Language = 'en', [string]$Detail = 'Standard')
            $source = Get-TestFullSource
            if ($Change) { & $Change $source }
            $result = New-TestAssessment $source $TestDrive
            return [pscustomobject]@{ Assessment = $result; Document = (New-IadDesignDocument $result (New-IadDecisionSet $result.assessmentId) AsIs $Language -Detail $Detail) }
        }
        function Get-Section {
            # Blocks that follow a heading, up to the next heading.
            param($Document, [string]$Title)
            $found = $false
            foreach ($block in $Document.Blocks) {
                if ($block.Kind -eq 'Heading') { if ($found) { return }; $found = $block.Text -match ('^[\d.]+ ' + [regex]::Escape($Title) + '$'); continue }
                if ($found) { $block }
            }
        }
        function Get-Title { param($Document, [int]$Level = 0) return @($Document.Blocks | Where-Object { $_.Kind -eq 'Heading' -and ($Level -eq 0 -or $_.Level -eq $Level) } | ForEach-Object Text) }
        $catalog = (Get-IadCatalog).types
        $contoso = New-Document
    }
    It 'describes every chapter and every type under its title (<_>)' -ForEach 'en', 'fr' {
        $document = if ($_ -eq 'en') { $contoso.Document } else { (New-Document -Language fr).Document }
        $labels = Get-IadLabelSet $_
        $number = 0
        foreach ($type in $catalog) {
            $labels["about.type.$($type.key)"] | Should -Not -BeNullOrEmpty -Because $type.key
            $labels["about.chapter.$($type.chapter)"] | Should -Not -BeNullOrEmpty -Because $type.chapter
            (Get-Section $document $labels["chapter.$($type.chapter)"])[0].Text | Should -BeExactly $labels["about.chapter.$($type.chapter)"]
            $blocks = @(Get-Section $document $type.displayName.$_)
            if ($blocks.Count -gt 0) { $number++; $blocks[0].Text | Should -BeExactly $labels["about.type.$($type.key)"] }
        }
        $number | Should -BeGreaterThan 30
    }
    It 'takes each description from Microsoft Learn' {
        $file = Read-IadJsonFile (Join-Path $PSScriptRoot '..\Labels\SmartM365.IntuneAssessmentDesign.Descriptions.json')
        foreach ($part in 'chapters', 'types', 'objects') {
            foreach ($entry in $file.$part.PSObject.Properties) {
                $entry.Value.source | Should -MatchExactly '^https://learn\.microsoft\.com/en-us/' -Because $entry.Name
                $entry.Value.checkedOn | Should -Match '^\d{4}-\d{2}-\d{2}$' -Because $entry.Name
                $entry.Value.en | Should -Not -BeNullOrEmpty -Because $entry.Name; $entry.Value.fr | Should -Not -BeNullOrEmpty -Because $entry.Name
            }
        }
        @($file.types.PSObject.Properties.Name | Sort-Object) | Should -Be @($catalog.key | Sort-Object)
    }
    It 'has no title without content (<_>)' -ForEach 'Summary', 'Standard', 'Full' {
        $blocks = @((New-Document -Detail $_).Document.Blocks)
        for ($i = 0; $i -lt $blocks.Count; $i++) {
            if ($blocks[$i].Kind -ne 'Heading' ) { continue }
            $i + 1 | Should -BeLessThan $blocks.Count
            $next = $blocks[$i + 1]
            ($next.Kind -ne 'Heading' -or $next.Level -gt $blocks[$i].Level) | Should -BeTrue -Because $blocks[$i].Text
        }
    }
    It 'starts every chapter and section with a text (<Kind>, <Detail>)' -ForEach @(foreach ($kind in 'AsIs', 'Target') { foreach ($detail in 'Summary', 'Standard', 'Full') { @{ Kind = $kind; Detail = $detail } } }) {
        $blocks = @((New-IadDesignDocument $contoso.Assessment (New-IadDecisionSet $contoso.Assessment.assessmentId) $Kind en -Detail $Detail -Draft:($Kind -eq 'Target')).Blocks)
        for ($i = 0; $i -lt $blocks.Count; $i++) { if ($blocks[$i].Kind -eq 'Heading' -and $blocks[$i].Level -le 2) { $blocks[$i + 1].Kind | Should -Be 'Text' -Because $blocks[$i].Text } }
    }
    It 'gives facts in the summary, and the scope in the appendices' {
        $titles = Get-Title $contoso.Document
        $titles[0..1] | Should -Be '1 Summary', '2 Architecture and connectors'
        [array]::FindIndex([string[]]$titles, [Predicate[string]] { $args[0] -match 'Scope and sources$' }) | Should -Be (1 + [array]::FindIndex([string[]]$titles, [Predicate[string]] { $args[0] -match '^\d+ Appendices$' }))
        $rows = @(Get-Section $contoso.Document 'Summary' | Where-Object Kind -EQ 'Table')[0].Rows
        @($rows | ForEach-Object { $_[0] }) | Should -Be 'Objects', 'Managed platforms', 'Assignments', 'Connectors and tokens', 'Types not read'
        ($rows | Where-Object { $_[0] -eq 'Assignments' })[1] | Should -Match 'assigned: 40\. With an assignment: 38\. Without: 2 '
        ($rows | Where-Object { $_[0] -eq 'Types not read' })[1] | Should -Match 'Access denied: Remote Help settings'
    }
    It 'puts the tenant settings before the cleanup rules' {
        $document = (New-Document { param($s) $type = Get-TestType $s 'TenantSetting'; $type.objects = @([pscustomobject]@{ '@odata.type' = '#microsoft.graph.managedDeviceCleanupRule'; id = '00000000-0000-4000-8000-000000009901'; displayName = 'A cleanup rule'; deviceInactivityBeforeRetirementInDays = 90 }) + @($type.objects) }).Document
        @(Get-Title $document 3)[0..1] | Should -Be '2.1.1 Intune tenant settings', '2.1.2 A cleanup rule'
    }
    It 'describes an object with its own description, or says that it has none' {
        (Get-Section $contoso.Document 'FLT-Windows-11').Text | Should -Contain 'Description: Postes Windows 11'
        (Get-Section $contoso.Document 'WIN-ESP-Standard').Text | Should -Contain 'Description: none in Intune'
        (Get-Section $contoso.Document 'CA-MFA-Outside').Text | Should -Not -Contain 'Description: none in Intune'
    }
    It 'shows the tags and the categories in one table, with the use of each tag' {
        $tags = @(Get-Section $contoso.Document 'Scope tags' | Where-Object Kind -EQ 'Table')
        $tags.Count | Should -Be 1
        ($tags[0].Rows | Where-Object { $_[0] -eq 'Paris' })[2] | Should -Be 'Endpoint security policies (1)'
        @(Get-Section $contoso.Document 'Device categories' | Where-Object Kind -EQ 'Table')[0].Rows.Count | Should -Be 2
        Get-Title $contoso.Document 3 | Should -Not -Match '^[\d.]+ (Paris|Default|Bureau|Mobile|Bureautique)$'
    }
    It 'says when no object uses a tag' {
        $document = (New-Document { param($s) $type = Get-TestType $s 'ScopeTag'; $type.objects = @($type.objects) + [pscustomobject]@{ id = '77'; displayName = 'Lyon' } }).Document
        (@(Get-Section $document 'Scope tags' | Where-Object Kind -EQ 'Table')[0].Rows | Where-Object { $_[0] -eq 'Lyon' })[2] | Should -Be 'No object read'
    }
    It 'keeps the licenses that contain an Intune plan, and says what it leaves out' {
        $document = (New-Document {
                param($s)
                $plan = (Read-IadJsonFile (Join-Path $PSScriptRoot '..\Catalog\SmartM365.IntuneAssessmentDesign.Licenses.json')).plans.PSObject.Properties.Name[0]
                $sku = { param($name, $plans) $o = [pscustomobject]@{ id = "sku-$name"; skuId = "sku-$name"; skuPartNumber = $name; capabilityStatus = 'Enabled'; consumedUnits = 3; prepaidUnits = [pscustomobject]@{ enabled = 10 } }; if ($null -ne $plans) { $o | Add-Member servicePlans @($plans | ForEach-Object { [pscustomobject]@{ servicePlanId = $_; servicePlanName = 'x' } }) }; $o }
                (Get-TestType $s 'License').objects = @((& $sku 'SPE_E3'), (& $sku 'FLOW_FREE'), (& $sku 'CONTOSO_UNKNOWN'), (& $sku 'CONTOSO_BUNDLE' @($plan)), (& $sku 'CONTOSO_OTHER' @('00000000-0000-4000-8000-000000009902')))
            }).Document
        $blocks = @(Get-Section $document 'Licenses')
        $table = @($blocks | Where-Object Kind -EQ 'Table')
        $table.Count | Should -Be 1
        @($table[0].Rows | ForEach-Object { $_[0] }) | Should -Be 'CONTOSO_BUNDLE', 'Microsoft 365 E3 (SPE_E3)'
        $table[0].Rows[0][1..4] | Should -Be 'Microsoft Intune Plan 1', '10', '3', 'Enabled'
        $blocks.Text | Should -Contain 'Subscriptions without an Intune service plan, not shown: 2.'
        $blocks.Text | Should -Contain 'Subscriptions whose content is not known, to check by hand: CONTOSO_UNKNOWN.'
    }
    It 'shows an expired Apple push certificate, and the rule reports it' {
        $case = New-Document { param($s) (Get-TestType $s 'ApplePushCertificate').objects[0].expirationDateTime = '2026-05-04T00:00:00Z' }
        (@(Get-Section $case.Document 'Summary' | Where-Object Kind -EQ 'Table')[0].Rows | Where-Object { $_[0] -eq 'Connectors and tokens' })[1] | Should -Match 'Apple MDM push certificate: expired on 2026-05-04, before the collection'
        (Get-TestResult $case.Assessment 'IAD-CON-001').result | Should -Be 'NonCompliant'
        @($case.Assessment.recommendations | Where-Object ruleId -EQ 'IAD-CON-001').Count | Should -Be 1
    }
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
    It 'Word: colors and fonts come from the Smart365 theme (<Kind>, <Language>)' -ForEach @(foreach ($kind in 'AsIs', 'Target') { foreach ($language in 'en', 'fr') { @{ Kind = $kind; Language = $language } } }) {
        $file = Join-Path $TestDrive "t-$Kind-$Language.docx"; Save-IadWordFile (New-IadDesignDocument $assessment $set $Kind $Language -Draft:($Kind -eq 'Target')) $file
        $theme = ([xml](Get-Part $file 'word/theme/theme1.xml')).theme
        $theme.name | Should -Be 'Smart365'
        $theme.themeElements.clrScheme.ChildNodes.Count | Should -Be 12
        $theme.themeElements.fontScheme.minorFont.latin.typeface | Should -Be 'Segoe UI'
        $styles = Get-Part $file 'word/styles.xml'
        $styles | Should -Not -Match 'w:ascii="|w:color w:val="[0-9A-F]{6}"/>'
        # The value written for the programs that do not read themes is the one of the theme.
        $slot = @{ text1 = 'dk1'; background1 = 'lt1'; text2 = 'dk2'; background2 = 'lt2'; hyperlink = 'hlink' }
        $found = [regex]::Matches($styles, '(?:w:val|w:color|w:fill)="([0-9A-F]{6})" w:theme(?:Color|Fill)="(\w+)"')
        $found.Count | Should -BeGreaterThan 15
        foreach ($match in $found) { $name = $match.Groups[2].Value; if ($slot.ContainsKey($name)) { $name = $slot[$name] }; $theme.themeElements.clrScheme.$name.srgbClr.val | Should -Be $match.Groups[1].Value }
        # Copyright on the left, link to the site, page number.
        $footer = [xml](Get-Part $file 'word/footer1.xml')
        $footer.DocumentElement.InnerText | Should -Match ('^{0} {1} WorkplaceCloudHub - workplacecloudhub\.com' -f [char]0xA9, [datetime]::Now.Year)
        $footer.DocumentElement.InnerText | Should -Match ' PAGE '
        $link = $footer.GetElementsByTagName('w:hyperlink'); $link.Count | Should -Be 1
        $relation = ([xml](Get-Part $file 'word/_rels/footer1.xml.rels')).Relationships.Relationship
        $relation.Id | Should -Be $link[0].GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $relation.Target | Should -Be 'https://workplacecloudhub.com'; $relation.TargetMode | Should -Be 'External'
    }
    It 'Excel: same theme, copyright on each printed page, one link to the site' {
        $file = Join-Path $TestDrive 'l.xlsx'; $sheets = New-IadChangeWorkbook $assessment $set en; Save-IadExcelFile $sheets 'x' $file
        ([xml](Get-Part $file 'xl/theme/theme1.xml')).theme.name | Should -Be 'Smart365'
        foreach ($i in 1..$sheets.Count) { ([xml](Get-Part $file "xl/worksheets/sheet$i.xml")).worksheet.headerFooter.oddFooter | Should -Match 'WorkplaceCloudHub - workplacecloudhub\.com' }
        $about = ([xml](Get-Part $file "xl/worksheets/sheet$($sheets.Count).xml")).worksheet
        $cell = $about.sheetData.row.c | Where-Object r -EQ $about.hyperlinks.hyperlink.ref
        $cell.is.t.InnerText | Should -Be 'https://workplacecloudhub.com'
        ([xml](Get-Part $file "xl/worksheets/_rels/sheet$($sheets.Count).xml.rels")).Relationships.Relationship.Target | Should -Be 'https://workplacecloudhub.com'
    }
    It 'Excel: 25 columns, filters, frozen rows, lists, no formula' {
        $file = Join-Path $TestDrive 'a.xlsx'; Save-IadExcelFile (New-IadChangeWorkbook $assessment $set fr) 'x' $file
        $raw = Get-Part $file 'xl/worksheets/sheet1.xml'; $sheet = [xml]$raw
        $sheet.worksheet.sheetData.row[1].c.Count | Should -Be 25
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCA0UudMuD++Ksy1
# icUIB4Fq4ZjauCWwfyHuZza19+l17KCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIGvzv0FfdjT/GgOGVvnihwxGbkLS+mnt8sHoVkGvgTSxMA0GCSqG
# SIb3DQEBAQUABIIBgGUbyIXjJfkCdemD90QhSbUaY0Ul9z7KBoNT6D45dNni20pV
# HXTWo6iOW1s8TtCTzQgZlwt8aVI6OucBDCviD2a4y2h3had3yqIZ7mjggvo51uSl
# 2LSMo8edKCUEP2I19mYcTKKRIhR5ossDmuzYxShG5S10sIKr5K2D5gnmtiVZr8Hy
# 2oxdbDebqrLJmCQ52acC7fnfAHo4coic6r3wE8Ve4N+T8qOuDTxzaDZc/d+OzsP8
# 5Jf2b3+XOqMGJu2cUg1rN23QpPknRobf5VbbJ4XH9Q8PVF6/kDFQ4OrESv6FrSnI
# WJRbOiTmK0jO16q0pQ+S+zxhS+/HfBPFWuK98r6zOUWVExGLsKnpB6X7AciCT8x3
# 3yVBIm+8onfjT5t/3aq6LEZiYoa/ixe3kx9M4eQo3WJQU2khzDIr0avtpxCMDGIC
# HVAY0/dJR/F/GBBs0BsWEq+NvKQGHywWnVujFSpNElVEaKSUvuFx9S9+ptp18Xww
# XEcGKeUeA1Xz2ONVg6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcyMDI3
# MzBaMC8GCSqGSIb3DQEJBDEiBCAvwRzwd7BL57uAVWgdxZdKXWsouk1NeqX62yV8
# bR77OTANBgkqhkiG9w0BAQEFAASCAgAiqZMsJm/7wpsUUe7SZdYc0W+wZu2Y5bJk
# yyFsLqEboMY6D5X6jp3AVy+PukzzDpFx1QCVsNMRmfN+T/iJq2XGrMB+mEyg+hlW
# dsfqVsS5zuJwMakUOrCKszMio/bKSuF7MbJwWBlDcr2Evpn6DGTBFtaqiv3wIww6
# aeuwnEu6Icz9v/fxL1hTv1/fH2XfhImZ5uriXhsb9EeW5sUpzVhNlYgP0akfDD9w
# BZ9EVKEF/Rgtzn0oRgR2g8cZ34o72zYDyyh949X3QhrajcvgClhhAbAFoWaf8aZ2
# 9c9AcaEy65XUZw3GFncd9aH9y/KvErzzkmABptxCqVhevbxqteBy/3PE4YavYpFT
# 5DewJFeUFrGkTDISmh6O3IVVxlR61higw0EeN9veYmYd/99pktCGCDO0GgBWSXcc
# B2fD4nMupVD/pYJgxlCKvKb9tu4CG7hMCN4Wk9/sPBUR5Ci+JOGUjEggvlaaydBc
# xmfBWPWF8pVQw+/wyroOrKAufefyShw1Xfvic7PJcvaRNwfGQJyy80YLCaK3WQo+
# dBE/IAWTGSso4qgvs5fLZFHiTNsrFC2Xh9BBjMwg+DluryNvV0pAOR+cZz2xXfAj
# pKhkX/CwCRmDYYsD/mqXDKErprVWyELWwzIcQ9uiAFGkuQHp9GLAO7pt18XF1r5I
# LUAI7qFH+A==
# SIG # End signature block
