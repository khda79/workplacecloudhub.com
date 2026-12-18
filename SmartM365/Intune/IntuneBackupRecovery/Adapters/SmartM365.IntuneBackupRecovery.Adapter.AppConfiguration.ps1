<#
.SYNOPSIS
    Managed device app configuration adapter. Export uses the Generic path; targeted app IDs are references to remap (L3/L4).

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
Register-IbrAdapter -Name 'AppConfiguration' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        if (@(Get-IbrPathValue -InputObject $Item.Body -Path 'targetedMobileApps[]').Count -eq 0) {
            Add-IbrExportWarning -Item $Item -Message 'No targeted app is set: the policy cannot be restored without at least one target app.'
        }
    }
}
