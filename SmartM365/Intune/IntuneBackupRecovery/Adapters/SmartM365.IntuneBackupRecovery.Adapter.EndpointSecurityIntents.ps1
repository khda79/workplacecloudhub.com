<#
.SYNOPSIS
    Legacy endpoint security intents adapter. Export uses the Generic path (settings and categories children); restore through createInstance arrives in L3.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
Register-IbrAdapter -Name 'EndpointSecurityIntents' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        if ((Get-IbrPropertyText -InputObject $Item.Body -Path 'isMigratingToConfigurationPolicy') -eq 'True') {
            Add-IbrExportWarning -Item $Item -Message 'This intent is being migrated by Microsoft to a Settings Catalog policy; restore of the legacy template may not be possible.'
        }
    }
}
