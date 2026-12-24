#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the masking of saved objects in the windows. Every secret below is invented.

.VERSION
    0.4.0
#>

BeforeDiscovery {
    $catalog = Get-Content -LiteralPath (Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -Raw | ConvertFrom-Json
    $secretNames = @($catalog.types.secretProperties | ForEach-Object { ([string]$_ -split '\.')[-1] } | Sort-Object -Unique)
    $scriptNames = @($catalog.types.contentFiles.path | ForEach-Object { ([string]$_ -split '\.')[-1] } | Where-Object { $_ -ne 'value' } | Sort-Object -Unique)
}

BeforeAll {
    . (Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'SmartM365.IntuneBackupRecovery.Gui.Masking.ps1')
    function New-MaskEnvelope {
        param([string]$Json, [string[]]$Included = @(), [string[]]$Missing = @())
        [pscustomobject]@{ ibr = [pscustomobject]@{ secretsIncluded = $Included; secretsNotExported = $Missing }; object = ($Json | ConvertFrom-Json) }
    }
    function Get-MaskText { param($Envelope, [switch]$ShowContent) (Get-IbrGuiDisplayObject -Envelope $Envelope -ShowContent:$ShowContent).Object | ConvertTo-Json -Depth 50 }
}

Describe 'Masking: secret values stay hidden, even with the content shown' {
    It 'hides <Name>' -ForEach @(
        @{ Name = 'a Wi-Fi key returned by Graph'; Json = '{"preSharedKey":"S3CRET"}' }
        @{ Name = 'a nested password'; Json = '{"a":[{"b":{"localAdminPassword":"S3CRET"}}]}' }
        @{ Name = 'an encrypted OMA-URI value'; Json = '{"omaSettings":[{"@odata.type":"#microsoft.graph.omaSettingString","isEncrypted":true,"value":"S3CRET"}]}' }
        @{ Name = 'a Settings Catalog secret'; Json = '{"settings":[{"settingInstance":{"simpleSettingValue":{"@odata.type":"#microsoft.graph.deviceManagementConfigurationSecretSettingValue","value":"S3CRET"}}}]}' }
        @{ Name = 'a path listed as included secret'; Json = '{"list":[{"plain":"S3CRET"}]}'; Included = 'list[0].plain (from Graph)' }
        @{ Name = 'an object listed as missing secret'; Json = '{"holder":{"value":"S3CRET"}}'; Missing = 'holder' }
        @{ Name = 'a numeric value at a listed path'; Json = '{"list":[{"plain":73310}]}'; Included = 'list[0].plain'; Value = '73310' }
        @{ Name = 'a token'; Json = '{"encryptedValueToken":"S3CRET"}' }
    ) {
        $envelope = New-MaskEnvelope -Json $Json -Included @($Included | Where-Object { $_ }) -Missing @($Missing | Where-Object { $_ })
        $secret = if ($Value) { $Value } else { 'S3CRET' }
        foreach ($show in $false, $true) {
            $text = Get-MaskText $envelope -ShowContent:$show
            $text | Should -Not -Match $secret
            $text | Should -Match 'secret value, hidden'
        }
        (Get-IbrGuiDisplayObject -Envelope $envelope).HiddenSecrets | Should -Be 1
        # The opened backup is not changed.
        $envelope.object | ConvertTo-Json -Depth 50 | Should -Match $secret
    }

    It 'hides the catalog secret property <_>' -ForEach $secretNames {
        Get-MaskText (New-MaskEnvelope -Json ('{"' + $_ + '":"S3CRET"}')) -ShowContent | Should -Not -Match 'S3CRET'
    }
}

Describe 'Masking: content hidden until it is asked for' {
    It 'hides <Name> by default and shows it on request' -ForEach @(
        @{ Name = 'an OMA-URI value'; Json = '{"omaSettings":[{"@odata.type":"#microsoft.graph.omaSettingString","isEncrypted":false,"value":"VISIBLE42"}]}' }
        @{ Name = 'an integer OMA-URI value'; Json = '{"omaSettings":[{"@odata.type":"#microsoft.graph.omaSettingInteger","value":73310}]}'; Text = '73310' }
        @{ Name = 'an app configuration value'; Json = '{"settings":[{"appConfigKey":"k","appConfigKeyValue":"VISIBLE42"}]}' }
        @{ Name = 'a managed app setting'; Json = '{"customSettings":[{"name":"k","value":"VISIBLE42"}]}' }
        @{ Name = 'a command line'; Json = '{"installCommandLine":"VISIBLE42"}' }
    ) {
        $expected = if ($Text) { $Text } else { 'VISIBLE42' }
        $envelope = New-MaskEnvelope -Json $Json
        Get-MaskText $envelope | Should -Not -Match $expected
        (Get-IbrGuiDisplayObject -Envelope $envelope).HiddenContents | Should -Be 1
        Get-MaskText $envelope -ShowContent | Should -Match $expected
    }

    It 'hides the script property <_> of the catalog' -ForEach $scriptNames {
        Get-MaskText (New-MaskEnvelope -Json ('{"rules":[{"' + $_ + '":"VISIBLE42"}]}')) | Should -Not -Match 'VISIBLE42'
    }
}

Describe 'Masking: the rest is shown as saved' {
    It 'keeps ordinary values, empty lists, single-item lists, null and password rules' {
        $json = '{"displayName":"Contoso","passwordRequired":true,"passwordMinimumLength":12,"passwordRequiredType":"alphanumeric","empty":[],"one":["a"],"nothing":null,"preSharedKey":null,"password":"","nested":{"value":5}}'
        Get-MaskText (New-MaskEnvelope -Json $json) | ConvertFrom-Json | ConvertTo-Json -Depth 5 -Compress | Should -Be $json
    }

    It 'accepts an envelope without the secret lists' {
        (Get-IbrGuiDisplayObject -Envelope ([pscustomobject]@{ ibr = [pscustomobject]@{}; object = [pscustomobject]@{ id = '1' } })).Object.id | Should -Be '1'
    }
}
