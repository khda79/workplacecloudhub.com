#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

# A fictitious Graph server answers from the fictitious tenant: what is read must give the same assessment.
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    function New-HttpError { param([int]$Status) $e = [InvalidOperationException]::new('secret value in the message'); $e.Data['StatusCode'] = $Status; return $e }
    function New-Server {
        # Address -> answer. Lists hold the objects without their children, like Graph.
        param($Source)
        $map = @{}; $definitions = $Source.labels
        $list = { param($values) @{ value = @($values) } }
        foreach ($type in (Get-IadCatalog).types) {
            $entry = Get-TestType $Source $type.key
            $endpoint = $type.endpoints[0]; $path = $endpoint.path
            if ($type.key -eq 'AppProtectionPolicy' -or $type.key -eq 'WindowsInformationProtection' -or $type.key -eq 'TenantSetting') { foreach ($e in $type.endpoints) { if (-not $map.ContainsKey($e.path)) { $map[$e.path] = & $list @() } } }
            if ($entry.state -eq 'Denied') { $map[$path] = 403; continue }
            if ($endpoint.PSObject.Properties['singleton']) { $map[$path] = if (@($entry.objects).Count -gt 0) { $entry.objects[0] } else { 404 }; continue }
            if (-not $map.ContainsKey($path)) { $map[$path] = & $list @() }
            foreach ($object in $entry.objects) {
                $o = Copy-IadJsonValue $object; $root = "$path/$($o.id)"
                foreach ($child in $type.children) {
                    $values = @($o.($child.name))
                    if ($child.PSObject.Properties['expand']) { foreach ($v in $values) { $v | Add-Member settingDefinitions @($definitions.PSObject.Properties | ForEach-Object { [pscustomobject]@{ id = $_.Name; displayName = $_.Value.name; options = @(if ($_.Value.PSObject.Properties['options']) { $_.Value.options.PSObject.Properties | ForEach-Object { [pscustomobject]@{ itemId = $_.Name; displayName = $_.Value } } }) } }) -Force } }
                    if ($child.PSObject.Properties['perItem']) { foreach ($v in $values) { $map["$root/$($child.name)/$($v.id)/presentationValues"] = & $list $v.presentationValues; $v.PSObject.Properties.Remove('presentationValues') } }
                    if ($child.name -eq 'roleAssignments') { foreach ($v in $values) { $map["/deviceManagement/roleAssignments/$($v.id)"] = $v }; $values = @($values | ForEach-Object { [pscustomobject]@{ id = $_.id; displayName = $_.displayName } }) }
                    $map["$root/$($child.name)"] = & $list $values; $o.PSObject.Properties.Remove($child.name)
                }
                if ($type.assignments -eq 'path') { $map["$root/assignments"] = & $list $o.assignments; $o.PSObject.Properties.Remove('assignments') }
                $map[$root] = $o
                $map[$path].value += $o
            }
        }
        $map['/organization'] = & $list @([pscustomobject]@{ displayName = 'Contoso' }); $map['/groups'] = & $list $Source.groups
        $map['/deviceManagement/managedDeviceOverview'] = @{ deviceOperatingSystemSummary = @{ windowsCount = 420; iosCount = 150; macOSCount = 0; androidCount = 0 } }
        return $map
    }
    function Start-Server { param([hashtable]$Map) $script:map = $Map; Clear-IadGraphJournal; Set-IadGraphTransport -SleepMultiplier 0 { param($uri) $path = [Uri]::UnescapeDataString(([Uri]$uri).AbsolutePath) -replace '^/(beta|v1\.0)', ''; $answer = $map[$path]; if ($null -eq $answer) { throw (New-HttpError 404) }; if ($answer -is [int]) { throw (New-HttpError $answer) }; ConvertTo-IadJson $answer } }
    $everything = @((Get-IadCatalog).types.key | Where-Object { $_ -ne 'MobilityScope' })
    $tenant = [pscustomobject]@{ Name = 'test'; AuthMode = 'Delegated'; TenantId = '00000000-0000-4000-8000-000000000001'; Environment = 'Test' }
}
AfterAll { Set-IadGraphTransport -Transport $null; Set-IadGraphReadPath -Path @() }

Describe 'Reading a tenant' {
    It 'gives the same objects and the same results as the fictitious collection' {
        # The enrollment scope has its own test: two addresses give the same object.
        $source = Get-TestFullSource; $scope = Get-TestType $source 'MobilityScope'; $scope.state = 'NotRequested'; $scope.objects = @(); Start-Server (New-Server $source)
        $read = Read-IadTenantSource -TenantProfile $tenant -TypeKey $everything
        @($read.types | Where-Object { $_.state -notin 'Read', 'Empty', 'Denied', 'NotRequested' }).Count | Should -Be 0; ($read.types | Where-Object state -EQ 'Denied').key | Should -Be 'RemoteAssistance'
        $a = New-TestAssessment $read $TestDrive; $b = New-TestAssessment $source $TestDrive
        $a.configuration.Count | Should -Be $b.configuration.Count
        ConvertTo-IadJson @($a.configuration | Sort-Object typeKey, id | Select-Object typeKey, name, platform, settings, assignments, contents) | Should -Be (ConvertTo-IadJson @($b.configuration | Sort-Object typeKey, id | Select-Object typeKey, name, platform, settings, assignments, contents))
        ($a.findings | ForEach-Object { "$($_.ruleId) $($_.result)" }) | Should -Be ($b.findings | ForEach-Object { "$($_.ruleId) $($_.result)" })
        @((Get-IadGraphJournal) | Where-Object method -NE 'GET').Count | Should -Be 0; $read.tenant.displayName | Should -Be 'Contoso'
    }
    It 'adds the type that Graph leaves out for an app protection policy' {
        $map = New-Server (Get-TestFullSource); $path = '/deviceAppManagement/iosManagedAppProtections'
        foreach ($o in $map[$path].value) { $o.PSObject.Properties.Remove('@odata.type') }
        Start-Server $map
        $read = Get-TestType (Read-IadTenantSource -TenantProfile $tenant -TypeKey 'AppProtectionPolicy') 'AppProtectionPolicy'
        @($read.objects).Count | Should -BeGreaterThan 0
        foreach ($o in $read.objects) { $o.'@odata.type' | Should -Be '#microsoft.graph.iosManagedAppProtection' }
    }
    It 'reads a shared list once' { Start-Server (New-Server (Get-TestFullSource)); [void](Read-IadTenantSource -TenantProfile $tenant); @((Get-IadGraphJournal) | Where-Object path -EQ '/beta/deviceManagement/configurationPolicies').Count | Should -Be 1 }
    It 'HTTP <Status> on a list gives <State>, and the other types are read' -ForEach @(@{ Status = 403; State = 'Denied' }, @{ Status = 401; State = 'Denied' }, @{ Status = 500; State = 'Failed' }, @{ Status = 404; State = 'Failed' }) {
        $map = New-Server (Get-TestFullSource); $map['/deviceManagement/deviceCompliancePolicies'] = $Status; Start-Server $map
        $read = Read-IadTenantSource -TenantProfile $tenant -TypeKey 'CompliancePolicy', 'DeviceCategory'
        (Get-TestType $read 'CompliancePolicy').state | Should -Be $State; (Get-TestType $read 'CompliancePolicy').reason | Should -Be "HTTP $Status"; (Get-TestType $read 'DeviceCategory').state | Should -Be 'Read'; (Get-TestType $read 'ScopeTag').state | Should -Be 'NotRequested'
    }
    It 'one object that fails makes the type incomplete, never compliant' {
        $source = Get-TestFullSource; $map = New-Server $source; $id = ((Get-TestType $source 'EndpointSecurityPolicy').objects | Where-Object name -EQ 'WIN-AV-Defender').id
        $map["/deviceManagement/configurationPolicies/$id/assignments"] = 500; Start-Server $map
        $read = Read-IadTenantSource -TenantProfile $tenant; $type = Get-TestType $read 'EndpointSecurityPolicy'; $type.state | Should -Be 'Failed'; $type.objects.Count | Should -BeGreaterThan 0
        $c = New-TestCollection $read $TestDrive; $c.Incomplete | Should -BeTrue; $c.Problems.code | Should -Not -Contain 'CountMismatch'
        (Get-TestResult (New-IadAssessment $c (Get-IadRuleSet)) 'IAD-SEC-004').result | Should -Not -Be 'Compliant'
    }
    It 'an object deleted meanwhile is left out' { $source = Get-TestFullSource; $map = New-Server $source; $id = (Get-TestType $source 'AutopilotProfile').objects[0].id; $map.Remove("/deviceManagement/windowsAutopilotDeploymentProfiles/$id/assignments"); Start-Server $map; (Get-TestType (Read-IadTenantSource -TenantProfile $tenant -TypeKey 'AutopilotProfile') 'AutopilotProfile').state | Should -Be 'Empty' }
    It 'a cut list of assignments is refused' { $source = Get-TestFullSource; $map = New-Server $source; $o = $map['/deviceManagement/deviceShellScripts'].value[0]; $map["/deviceManagement/deviceShellScripts/$($o.id)"] | Add-Member 'assignments@odata.nextLink' 'x'; Start-Server $map; (Get-TestType (Read-IadTenantSource -TenantProfile $tenant -TypeKey 'ShellScript') 'ShellScript').state | Should -Be 'Failed' }
    It 'without device, the platforms come from the policies' { $map = New-Server (Get-TestFullSource); $map['/deviceManagement/managedDeviceOverview'] = @{ deviceOperatingSystemSummary = @{ windowsCount = 0 } }; Start-Server $map; $read = Read-IadTenantSource -TenantProfile $tenant; $read.PSObject.Properties.Name | Should -Not -Contain 'managedPlatforms'; $a = New-TestAssessment $read $TestDrive; $a.collection.platforms | Should -Contain 'macOS' }
    It 'refuses an unknown type' { { Read-IadTenantSource -TenantProfile $tenant -TypeKey 'Nothing' } | Should -Throw '*Unknown type*' }
    It 'asks only for read permissions, and its addresses hold no list of devices or users' { foreach ($p in (Get-IadReadPermission)) { $p | Should -MatchExactly '^\w+\.Read\.All$' }; (Get-IadReadPath) | Should -Not -Contain '/deviceManagement/managedDevices'; (Get-IadReadPath) | Should -Not -Contain '/users' }
}

Describe 'Entra option' {
    BeforeAll { $option = 'ConditionalAccessPolicy', 'NamedLocation', 'MobilityScope' }
    It 'is off: no address, no permission, no request' {
        (Get-IadReadPath) -match '^/(identity|policies)' | Should -BeNullOrEmpty; (Get-IadReadPermission) | Should -Not -Contain 'Policy.Read.All'
        Start-Server (New-Server (Get-TestFullSource)); $read = Read-IadTenantSource -TenantProfile $tenant
        foreach ($key in $option) { (Get-TestType $read $key).state | Should -Be 'NotRequested' }
        @((Get-IadGraphJournal) | Where-Object path -Match '/(identity|policies)').Count | Should -Be 0
        { Invoke-IadGraphGet -Path '/identity/conditionalAccess/policies' -Api 'v1.0' } | Should -Throw
        $a = New-TestAssessment $read $TestDrive; (Get-TestResult $a 'IAD-CA-001').result | Should -Be 'NotEvaluated'; (Get-TestResult $a 'IAD-CMP-001').result | Should -Be 'ManualCheck'; (Get-TestResult $a 'IAD-ENR-003').result | Should -Be 'ManualCheck'
        $a.collection.incomplete | Should -Be $true
        $text = ConvertTo-IadJson (New-IadDesignDocument $a (New-IadDecisionSet $a.assessmentId) AsIs en); $text | Should -Match 'Entra option not used'; @([regex]::Matches($text, 'Conditional Access policies')).Count | Should -BeLessThan 4
    }
    It 'is read when it is asked, with one more permission' {
        $keys = Get-IadTypeSelection -IncludeEntra; $keys.Count | Should -Be 59; (Get-IadReadPermission -TypeKey $keys) | Should -Contain 'Policy.Read.All'; (Get-IadTypeSelection).Count | Should -Be 56; Get-IadTypeSelection -TypeKey 'NamedLocation' | Should -Be 'NamedLocation'
    }
    It 'an application cannot read the enrollment scope: nothing is sent' {
        $app = $tenant.PSObject.Copy(); $app.AuthMode = 'Certificate'; Start-Server (New-Server (Get-TestFullSource))
        (Get-TestType (Read-IadTenantSource -TenantProfile $app -TypeKey 'MobilityScope') 'MobilityScope').state | Should -Be 'NotSupported'
        @((Get-IadGraphJournal) | Where-Object path -Match 'policies/mobile').Count | Should -Be 0
    }
    It 'counts the accounts, keeps the groups, and makes the ids of the scopes unique' {
        $source = Get-TestFullSource; $map = New-Server $source; $person = '00000000-0000-4000-8000-000000009999'
        $users = $map['/identity/conditionalAccess/policies'].value[0].conditions.users; $users.PSObject.Properties.Remove('excludeUserAccounts'); $users.excludeUsers = @($person, 'GuestsOrExternalUsers')
        foreach ($path in '/policies/mobileDeviceManagementPolicies', '/policies/mobileAppManagementPolicies') { $map[$path] = @{ value = @(@{ id = 'app'; displayName = 'Microsoft Intune'; appliesTo = 'selected'; includedGroups = @(@{ id = 'g'; displayName = 'GRP-X' }) }) } }
        Start-Server $map; $read = Read-IadTenantSource -TenantProfile $tenant -TypeKey $option
        ConvertTo-IadJson $read | Should -Not -Match $person
        $policy = (Get-TestType $read 'ConditionalAccessPolicy').objects[0]; $policy.conditions.users.excludeUserAccounts | Should -Be 1; $policy.conditions.users.excludeUsers | Should -Be 'GuestsOrExternalUsers'
        $scopes = (Get-TestType $read 'MobilityScope').objects; $scopes.id | Should -Be 'MDM-app', 'MAM-app'; $scopes[0].includedGroups | Should -Be 'GRP-X'
        @($read.groups).Count | Should -BeGreaterThan 0
    }
}
