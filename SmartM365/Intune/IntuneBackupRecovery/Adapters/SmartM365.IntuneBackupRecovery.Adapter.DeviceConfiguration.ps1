<#
.SYNOPSIS
    Device configuration adapter (template-based profiles and update rings). Reports encrypted OMA-URI values that are not exported and reads certificate navigation references.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
Register-IbrAdapter -Name 'DeviceConfiguration' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        $index = 0
        foreach ($setting in @(Get-IbrPathValue -InputObject $Item.Body -Path 'omaSettings[]')) {
            if ((Get-IbrPropertyText -InputObject $setting.Value -Path 'isEncrypted') -eq 'True') {
                $Item.Meta.secretsNotExported.Add(('omaSettings[{0}].value (encrypted)' -f $index))
            }
            $index++
        }

        $navigations = @()
        $property = $Type.PSObject.Properties['navigationReferences']
        if ($null -ne $property -and $null -ne $property.Value) { $navigations = @($property.Value | Where-Object { $_.odataType -eq $Item.ODataType }) }
        foreach ($navigation in $navigations) {
            $cast = ([string]$navigation.odataType).TrimStart('#')
            $uri = '{0}/{1}/{2}/{3}' -f $Context.EndpointPath.TrimEnd('/'), [Uri]::EscapeDataString($Item.SourceId), $cast, $navigation.navigation
            try {
                $response = Invoke-IbrGraphRequest -Method GET -Uri $uri -Api ([string]$Type.api) -Step ('{0} {1} {2}' -f $Type.key, $Item.SourceId, $navigation.navigation)
                $targets = if ($null -ne $response -and $response.PSObject.Properties['value']) { @($response.value) } elseif ($null -ne $response) { @($response) } else { @() }
                $ids = @($targets | ForEach-Object { Get-IbrPropertyText -InputObject $_ -Path 'id' } | Where-Object { $_ })
                $Item.Meta.navigationReferences.Add([pscustomobject][ordered]@{ navigation = [string]$navigation.navigation; ids = $ids })
                foreach ($id in $ids) { Add-IbrExportReference -Item $Item -Kind ([string]$navigation.kind) -Path ('navigation:' + $navigation.navigation) -Id $id }
            }
            catch {
                Add-IbrExportWarning -Item $Item -Message ("Navigation reference {0} not read: {1}" -f $navigation.navigation, $_.Exception.Message)
            }
        }
    }
}
