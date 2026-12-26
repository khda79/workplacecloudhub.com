<#
.SYNOPSIS
    Company portal profile adapter. At the creation Intune replaces four values by its own (blocked actions,
    remove and reset options, Configuration Manager apps, test tenant, 2026-12-25): they are sent again just
    after it. Intune never keeps an empty list of blocked actions: the report says so.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
function Get-IbrPortalSecondWrite {
    # Values to send again after the creation, or $null when the backup holds none.
    param([AllowNull()]$Object)
    $body = [ordered]@{}
    foreach ($name in 'companyPortalBlockedActions', 'isRemoveDeviceDisabled', 'isFactoryResetDisabled', 'showConfigurationManagerApps') {
        $value = Get-IbrObjectPropertyOrDefault $Object $name $null
        if ($null -eq $value -or ($name -eq 'companyPortalBlockedActions' -and @($value).Count -eq 0)) { continue }
        # A list of one value must stay a list: Intune refuses a single object (HTTP 400, test tenant, 2026-12-26).
        $body[$name] = if ($name -eq 'companyPortalBlockedActions') { , @($value) } else { $value }
    }
    if ($body.Count -eq 0) { return $null }
    return [pscustomobject]$body
}

function Test-IbrPortalEmptyBlockedAction {
    param([AllowNull()]$Object)
    return ($null -ne $Object -and $Object.PSObject.Properties['companyPortalBlockedActions'] -and @($Object.companyPortalBlockedActions | Where-Object { $null -ne $_ }).Count -eq 0)
}

$script:IbrPortalBlockedActionText = 'The backup has no blocked actions; Intune does not accept an empty list and keeps its own blocked actions. Check them in the portal profile.'

Register-IbrAdapter -Name 'CompanyPortal' -Hooks @{
    PlanCheck = {
        param($Envelope, $Type, $Context)
        if ($Context.Action -eq 'Create' -and (Test-IbrPortalEmptyBlockedAction -Object $Envelope.object)) { return [pscustomobject]@{ kind = 'Limitation'; message = $script:IbrPortalBlockedActionText } }
    }
    BeforeWrite = {
        param($Object, $Envelope, $Type, $Context)
        if (-not (Test-IbrPortalEmptyBlockedAction -Object $Object)) { return }
        if ($Context.Operation -eq 'Update') {
            if (Test-IbrPortalEmptyBlockedAction -Object $Context.CurrentObject) { return }
            $Context.Limitations.Add($script:IbrPortalBlockedActionText)
        }
        $Object.PSObject.Properties.Remove('companyPortalBlockedActions')
    }
    PreviewWrites = {
        param($Object, $Root, $TargetId, $Type, $Context)
        if ($Context.Operation -eq 'Create' -and $null -ne (Get-IbrPortalSecondWrite -Object $Object)) { return ('PATCH {0}/{1}' -f $Root, $TargetId) }
    }
    AfterWrite = {
        param($Body, $Envelope, $Type, $Context)
        if ($Context.Operation -ne 'Create') { return }
        $second = Get-IbrPortalSecondWrite -Object $Context.Object
        if ($null -ne $second) { [void](Invoke-IbrGraphRequest -Method PATCH -Uri (Get-IbrItemUri -EndpointPath $Context.EndpointPath -Id $Context.TargetId) -Api ([string]$Type.api) -Body $second -Step ('Values after creation {0} {1}' -f $Type.key, $Context.TargetId)) }
    }
}
