<#
.SYNOPSIS
    Settings Catalog adapter (configuration, endpoint security, compliance, device preparation). Reports secret setting values that are not exported and checks that every setting was read.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
function Find-IbrSecretSettingValue {
    param($Value, [string]$Path, [Collections.Generic.List[string]]$Found)
    if ($null -eq $Value -or $Value -is [string] -or $Value -is [ValueType]) { return }
    if ($Value -is [Collections.IList]) {
        $index = 0
        foreach ($element in $Value) { Find-IbrSecretSettingValue -Value $element -Path ('{0}[{1}]' -f $Path, $index) -Found $Found; $index++ }
        return
    }
    $odataType = $Value.PSObject.Properties['@odata.type']
    if ($null -ne $odataType -and [string]$odataType.Value -like '*SecretSettingValue') {
        $state = $Value.PSObject.Properties['valueState']
        $Found.Add(('{0} (valueState={1})' -f $Path, $(if ($state) { $state.Value } else { 'unknown' })))
        return
    }
    foreach ($property in $Value.PSObject.Properties) {
        $childPath = if ($Path) { '{0}.{1}' -f $Path, $property.Name } else { $property.Name }
        Find-IbrSecretSettingValue -Value $property.Value -Path $childPath -Found $Found
    }
}

Register-IbrAdapter -Name 'SettingsCatalog' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        $found = [Collections.Generic.List[string]]::new()
        $settings = $Item.Body.PSObject.Properties['settings']
        if ($null -ne $settings) { Find-IbrSecretSettingValue -Value $settings.Value -Path 'settings' -Found $found }
        foreach ($entry in $found) { $Item.Meta.secretsNotExported.Add($entry) }

        $expected = $Item.Body.PSObject.Properties['settingCount']
        if ($null -ne $expected -and $null -ne $expected.Value -and $null -ne $settings) {
            $read = @($settings.Value).Count
            if ([int]$expected.Value -ne $read) {
                Add-IbrExportWarning -Item $Item -Message ("settingCount is {0} but {1} settings were read." -f $expected.Value, $read)
            }
        }
    }
}
