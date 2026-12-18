<#
.SYNOPSIS
    Compliance policies adapter. Checks that scheduled actions were read: they are mandatory when the policy is created again.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
Register-IbrAdapter -Name 'Compliance' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        if (@(Get-IbrPathValue -InputObject $Item.Body -Path 'scheduledActionsForRule[]').Count -eq 0) {
            Add-IbrExportWarning -Item $Item -Message 'scheduledActionsForRule was not returned or is empty; Intune requires a block action when the policy is created.'
        }
    }
}
