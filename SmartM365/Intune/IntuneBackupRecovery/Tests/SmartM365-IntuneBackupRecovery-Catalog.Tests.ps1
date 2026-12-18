#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the catalog: validation rules, consistency with COVERAGE-MATRIX.md,
    partitions, exclusions and flags.

.VERSION
    0.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Catalog.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    $script:CatalogPath = Get-IbrTestCatalogPath
    $script:Catalog = Import-IbrCatalog -Path $script:CatalogPath -KnownAdapters (Get-IbrAdapterName)
    function Get-BrokenCatalog { Read-IbrJsonFile -Path $script:CatalogPath }
}

Describe 'Shipped catalog' {
    It 'is valid with the registered adapters' {
        @(Test-IbrCatalog -Catalog $script:Catalog -KnownAdapters (Get-IbrAdapterName)) | Should -BeNullOrEmpty
    }

    It 'has the 32 types of the coverage matrix' {
        @($script:Catalog.types).Count | Should -Be 32
        (@($script:Catalog.types | ForEach-Object matrixId | Sort-Object)) | Should -Be (1..32)
    }

    It 'declares no validated support level in this version' {
        @($script:Catalog.types | Where-Object { $_.supportValidated -ne 'None' }) | Should -BeNullOrEmpty
    }

    It 'matches the summary table of COVERAGE-MATRIX.md (type id, adapter, target level)' {
        $matrix = Get-Content -LiteralPath (Join-Path $script:AppRoot 'COVERAGE-MATRIX.md')
        $rows = @($matrix | Where-Object { $_ -match '^\| (\d+) \| [^|]+ \| [^|]+ \| [^|]+ \| ([^|]+) \| ([^|]+) \| - \| Doc \|$' })
        $rows.Count | Should -Be 32
        foreach ($row in $rows) {
            $cells = @($row.Trim('|').Split('|') | ForEach-Object Trim)
            $type = $script:Catalog.types | Where-Object { $_.matrixId -eq [int]$cells[0] }
            $type | Should -Not -BeNullOrEmpty
            $cells[4] | Should -BeLike ($type.adapter + '*') -Because "matrix row $($cells[0]) adapter"
            $cells[5] | Should -BeLike ($type.supportTarget + '*') -Because "matrix row $($cells[0]) target level"
        }
    }

    It 'keeps apps with content and store-synced apps export only' {
        ($script:Catalog.types | Where-Object key -eq 'AppWithContent').supportTarget | Should -Be 'ExportOnly'
        ($script:Catalog.types | Where-Object key -eq 'AppStoreSynced').supportTarget | Should -Be 'ExportOnly'
    }

    It 'requests read permissions plus Group.Read.All' {
        $permissions = Get-IbrRequiredReadPermission -Types @($script:Catalog.types)
        $permissions | Should -Contain 'Group.Read.All'
        $permissions | Should -Contain 'DeviceManagementConfiguration.Read.All'
        @($permissions | Where-Object { $_ -like '*ReadWrite*' }) | Should -BeNullOrEmpty
    }
}

Describe 'Catalog validation rules' {
    It 'rejects <Case>' -ForEach @(
        @{ Case = 'a duplicate key'; Change = { param($c) $c.types[1].key = $c.types[0].key }; Expected = '*duplicate key*' }
        @{ Case = 'an unknown adapter'; Change = { param($c) $c.types[0].adapter = 'Nope' }; Expected = '*unknown adapter*' }
        @{ Case = 'a validated level without evidence'; Change = { param($c) $c.types[0].supportValidated = 'Full' }; Expected = '*requires validationEvidence*' }
        @{ Case = 'a validated level above the target'; Change = { param($c) $t = $c.types | Where-Object key -eq 'DeviceConfiguration'; $t.supportValidated = 'Full'; $t | Add-Member validationEvidence 'test' }; Expected = '*above supportTarget*' }
        @{ Case = 'an unknown reference kind'; Change = { param($c) $c.types[1].references[0].kind = 'Unknown' }; Expected = '*reference kind*' }
        @{ Case = 'a shared endpoint without partition'; Change = { param($c) ($c.types | Where-Object key -eq 'WindowsUpdateRing').PSObject.Properties.Remove('partition') }; Expected = '*needs a partition*' }
        @{ Case = 'an overlapping partition value'; Change = { param($c) ($c.types | Where-Object key -eq 'AppStoreSynced').partition.include += '#microsoft.graph.winGetApp' }; Expected = '*included by*' }
        @{ Case = 'an endpoint with a query'; Change = { param($c) $c.types[0].endpoints[0].path = '/deviceManagement/roleScopeTags?$top=1' }; Expected = '*contain no query*' }
        @{ Case = 'an invalid catalog version'; Change = { param($c) $c.catalogVersion = '1' }; Expected = '*catalogVersion*' }
    ) {
        $catalog = Get-BrokenCatalog
        & $Change $catalog
        $errors = @(Test-IbrCatalog -Catalog $catalog -KnownAdapters (Get-IbrAdapterName))
        ($errors -join "`n") | Should -BeLike $Expected
    }
}

Describe 'Catalog rules on objects' {
    BeforeAll {
        function Get-Type([string]$Key) { $script:Catalog.types | Where-Object key -eq $Key }
    }

    It 'assigns each Settings Catalog family to exactly one type' -ForEach @(
        @{ Family = 'none'; Expected = 'SettingsCatalogPolicy' }
        @{ Family = 'endpointSecurityFirewall'; Expected = 'EndpointSecurityPolicy' }
        @{ Family = 'baseline'; Expected = 'EndpointSecurityPolicy' }
        @{ Family = 'enrollmentConfiguration'; Expected = 'AutopilotDevicePreparationPolicy' }
        @{ Family = 'deviceConfigurationScripts'; Expected = 'SettingsCatalogPolicy' }
    ) {
        $item = ConvertFrom-IbrJson ('{"id":"x","templateReference":{"templateFamily":"' + $Family + '"}}')
        $claims = @($script:Catalog.types | Where-Object { $_.endpoints.path -contains '/deviceManagement/configurationPolicies' -and (Test-IbrPartitionMatch -Type $_ -Item $item) })
        ($claims | ForEach-Object key) | Should -Be @($Expected)
    }

    It 'separates update rings from other device configurations' {
        $ring = ConvertFrom-IbrJson '{"id":"x","@odata.type":"#microsoft.graph.windowsUpdateForBusinessConfiguration"}'
        Test-IbrPartitionMatch -Type (Get-Type 'WindowsUpdateRing') -Item $ring | Should -BeTrue
        Test-IbrPartitionMatch -Type (Get-Type 'DeviceConfiguration') -Item $ring | Should -BeFalse
    }

    It 'excludes Microsoft built-in managed apps with a reason' {
        $app = ConvertFrom-IbrJson '{"id":"x","@odata.type":"#microsoft.graph.managedIOSStoreApp","appAvailability":"global"}'
        Get-IbrExclusionReason -Type (Get-Type 'AppWithoutContent') -Item $app | Should -Be 'Microsoft built-in managed app'
    }

    It 'flags built-in and default objects' {
        Get-IbrItemFlag -Type (Get-Type 'ScopeTag') -Item (ConvertFrom-IbrJson '{"id":"0","isBuiltIn":true}') | Should -Be @('BuiltIn')
        Get-IbrItemFlag -Type (Get-Type 'EnrollmentStatusPage') -Item (ConvertFrom-IbrJson '{"id":"x","priority":0}') | Should -Be @('Default')
        @(Get-IbrItemFlag -Type (Get-Type 'EnrollmentStatusPage') -Item (ConvertFrom-IbrJson '{"id":"x","priority":1}')) | Should -BeNullOrEmpty
    }

    It 'selects types by key and domain and rejects unknown names' {
        @(Select-IbrCatalogType -Catalog $script:Catalog -Domain 'Scripts').Count | Should -Be 4
        @(Select-IbrCatalogType -Catalog $script:Catalog -Key 'ScopeTag' -Domain 'Scripts').Count | Should -Be 5
        { Select-IbrCatalogType -Catalog $script:Catalog -Key 'Nope' } | Should -Throw '*Unknown type*'
        { Select-IbrCatalogType -Catalog $script:Catalog -Domain 'Nope' } | Should -Throw '*Unknown domain*'
    }
}
