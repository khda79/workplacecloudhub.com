<#
.SYNOPSIS
    Mobile apps adapter. Flags apps whose content cannot be exported and store-synced apps: both stay export only and are never recreated incomplete.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
Register-IbrAdapter -Name 'Apps' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        switch ([string]$Type.key) {
            'AppWithContent' { $Item.Meta.flags.Add('ContentNotExportable') }
            'AppStoreSynced' { $Item.Meta.flags.Add('StoreSynced') }
        }
    }
}
