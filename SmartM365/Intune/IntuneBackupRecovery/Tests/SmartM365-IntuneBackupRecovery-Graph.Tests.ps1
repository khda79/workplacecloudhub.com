#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for SmartM365.IntuneBackupRecovery.Graph.psm1. The transport is replaced;
    no network request is sent.

.VERSION
    0.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Graph.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 3 -SleepMultiplier 0
}

AfterAll { Set-IbrGraphTransport -Transport $null }

Describe 'Requests' {
    It 'retries on HTTP 429 and returns the parsed response' {
        $script:Calls = 0
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            $script:Calls++
            if ($script:Calls -lt 3) { throw (New-IbrFakeHttpException -StatusCode 429 -RetryAfterSeconds 7) }
            return '{"id":"1","lastModifiedDateTime":"2026-11-02T08:15:30.1234567Z"}'
        }
        $result = Invoke-IbrGraphRequest -Method GET -Uri '/deviceManagement/x/1' -Step 'Test'
        $script:Calls | Should -Be 3
        $result.lastModifiedDateTime | Should -Be '2026-11-02T08:15:30.1234567Z'
    }

    It 'stops after MaxRetries and reports the status and the step' {
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) throw (New-IbrFakeHttpException -StatusCode 503) }
        { Invoke-IbrGraphRequest -Method GET -Uri '/deviceManagement/x' -Step 'StepName' } | Should -Throw '*[StepName]*HTTP 503*'
    }

    It 'does not retry on HTTP 403 and exposes the status code' {
        $script:Calls = 0
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) $script:Calls++; throw (New-IbrFakeHttpException -StatusCode 403) }
        $caught = $null
        try { Invoke-IbrGraphRequest -Method GET -Uri '/deviceManagement/x' } catch { $caught = $_ }
        $script:Calls | Should -Be 1
        Get-IbrGraphErrorStatus -ErrorRecord $caught | Should -Be 403
    }

    It 'uses the v1.0 base for Api v1.0 and keeps absolute URIs' {
        Resolve-IbrGraphUri -Uri '/groups' -Api 'v1.0' | Should -Be 'https://graph.microsoft.com/v1.0/groups'
        Resolve-IbrGraphUri -Uri 'https://graph.microsoft.com/beta/x?$skiptoken=1' | Should -Be 'https://graph.microsoft.com/beta/x?$skiptoken=1'
    }

    It 'computes the retry delay from Retry-After, otherwise exponential with a cap' {
        Get-IbrRetryDelaySeconds -Attempt 1 -RetryAfterSeconds 12 | Should -Be 12
        Get-IbrRetryDelaySeconds -Attempt 3 -RetryAfterSeconds $null | Should -Be 8
        Get-IbrRetryDelaySeconds -Attempt 10 -RetryAfterSeconds $null | Should -Be 60
    }
}

Describe 'Collections' {
    It 'follows @odata.nextLink across pages' {
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            if ($Uri -like '*skiptoken=2') { return '{"value":[{"id":"3"}]}' }
            return '{"value":[{"id":"1"},{"id":"2"}],"@odata.nextLink":"https://graph.microsoft.com/beta/items?$skiptoken=2"}'
        }
        (@(Get-IbrGraphCollection -Uri '/items') | ForEach-Object id) | Should -Be @('1', '2', '3')
    }

    It 'returns an empty array for an empty collection' {
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) '{"value":[]}' }
        @(Get-IbrGraphCollection -Uri '/items').Count | Should -Be 0
    }

    It 'stops when Graph returns the same nextLink twice' {
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) '{"value":[{"id":"1"}],"@odata.nextLink":"https://graph.microsoft.com/beta/items?$skiptoken=same"}' }
        { Get-IbrGraphCollection -Uri '/items' } | Should -Throw '*same @odata.nextLink twice*'
    }

    It 'rejects a response that is not a collection' {
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) '{"id":"1"}' }
        { Get-IbrGraphCollection -Uri '/items' } | Should -Throw '*not a collection*'
    }
}

Describe 'Sign-in mode' {
    It 'resolves <Expected>' -ForEach @(
        @{ Profile = @{ AuthMode = 'Certificate'; DelegatedSignIn = 'Auto'; ClientId = 'x' }; DeviceCode = $false; Expected = 'Certificate' }
        @{ Profile = @{ AuthMode = 'Delegated'; DelegatedSignIn = 'Auto'; ClientId = 'x' }; DeviceCode = $false; Expected = 'Browser' }
        @{ Profile = @{ AuthMode = 'Delegated'; DelegatedSignIn = 'Auto'; ClientId = '' }; DeviceCode = $false; Expected = 'Wam' }
        @{ Profile = @{ AuthMode = 'Delegated'; DelegatedSignIn = 'Browser'; ClientId = 'x' }; DeviceCode = $true; Expected = 'DeviceCode' }
    ) {
        Resolve-IbrSignInMode -TenantProfile ([pscustomobject]$Profile) -UseDeviceCode:$DeviceCode | Should -Be $Expected
    }
}
