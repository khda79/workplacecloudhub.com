<#
.SYNOPSIS
    App protection and managed app configuration adapter. Checks that the protected apps were read with the policy.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
Register-IbrAdapter -Name 'AppProtection' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        if ($null -eq $Item.Body.PSObject.Properties['apps']) {
            Add-IbrExportWarning -Item $Item -Message 'The protected app list (apps) was not returned; restore would create the policy without target apps.'
        }
    }
}
