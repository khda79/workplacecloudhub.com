<#
.SYNOPSIS
    Scripts adapter (PowerShell, shell, remediations, custom attributes, compliance scripts). Script content is only returned by a per-item read; an empty content is reported.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
Register-IbrAdapter -Name 'Scripts' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        foreach ($content in @($Type.contentFiles)) {
            $values = @(Get-IbrPathValue -InputObject $Item.Body -Path ([string]$content.path) | Where-Object { $_.Value -is [string] -and $_.Value })
            if ($values.Count -eq 0) { Add-IbrExportWarning -Item $Item -Message ("Script content {0} is empty or was not returned." -f $content.path) }
        }
    }
}
