<#
.SYNOPSIS
    Policy set adapter. The items of a policy set point to other objects by their ids: each one is saved as
    a reference, so that a restore writes the ids of the target. The items and the assignments of an
    existing policy set are changed with its update action.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
# Kind of the object an item points to, by the Graph type of the item.
$script:IbrPolicySetKinds = @{
    mobileAppPolicySetItem                                     = 'App'
    deviceConfigurationPolicySetItem                           = 'DeviceConfiguration'
    deviceManagementConfigurationPolicyPolicySetItem           = 'SettingsCatalogPolicy'
    deviceCompliancePolicyPolicySetItem                        = 'CompliancePolicy'
    deviceManagementScriptPolicySetItem                        = 'PowerShellScript'
    managedAppProtectionPolicySetItem                          = 'AppProtectionPolicy'
    mdmWindowsInformationProtectionPolicyPolicySetItem         = 'WindowsInformationProtection'
    managedDeviceMobileAppConfigurationPolicySetItem           = 'ManagedDeviceAppConfiguration'
    targetedManagedAppConfigurationPolicySetItem               = 'ManagedAppConfiguration'
    windowsAutopilotDeploymentProfilePolicySetItem             = 'AutopilotProfile'
    windows10EnrollmentCompletionPageConfigurationPolicySetItem = 'EnrollmentStatusPage'
    enrollmentRestrictionsConfigurationPolicySetItem           = 'EnrollmentRestriction'
}

function Get-IbrPolicySetItemKind {
    # Reference kind of an item, or an empty string for an item the tool does not know.
    param([Parameter(Mandatory = $true)]$Item)
    $name = (Get-IbrPropertyText $Item '@odata.type') -replace '^#?microsoft\.graph\.', ''
    if ($name -eq 'deviceConfigurationPolicySetItem') {
        switch -Regex (Get-IbrPropertyText $Item 'itemType') {
            'groupPolicyConfiguration$' { return 'AdministrativeTemplate' }
            'windowsUpdateForBusinessConfiguration$' { return 'WindowsUpdateRing' }
        }
    }
    return [string]$script:IbrPolicySetKinds[$name]
}

function ConvertTo-IbrPolicySetItemBody {
    # What the tool writes of an item: no id, state nor name, which Intune gives, and no item type, which
    # Intune finds itself (HTTP 400 when it is sent, test tenant, 2026-12-26).
    param([Parameter(Mandatory = $true)]$Item)
    $copy = Copy-IbrJsonValue $Item
    Remove-IbrObjectProperty -InputObject $copy -Path @('id', 'createdDateTime', 'lastModifiedDateTime', 'status', 'errorCode', 'displayName', 'itemType') -Confirm:$false
    Remove-IbrWriteLinkProperty -Value $copy
    return $copy
}

function Get-IbrPolicySetItemChange {
    <#
    .SYNOPSIS
        Body of the update action that gives a policy set the wanted items, or $null when it already
        has them. An item is recognized by the object it points to.
    #>
    param([AllowNull()]$Wanted, [AllowNull()]$Current)
    $list = { param($Object) if ($null -ne $Object -and $Object.PSObject.Properties['items']) { @($Object.items | Where-Object { $null -ne $_ }) } }
    $text = { param($Item) ConvertTo-Json -InputObject (ConvertTo-IbrSortedValue -Value (ConvertTo-IbrPolicySetItemBody -Item $Item)) -Depth 30 -Compress }
    $wantedItems = @(& $list $Wanted); $currentItems = @(& $list $Current)
    $added = [Collections.Generic.List[object]]::new(); $updated = [Collections.Generic.List[object]]::new()
    foreach ($item in $wantedItems) {
        $payload = Get-IbrPropertyText $item 'payloadId'
        $existing = @($currentItems | Where-Object { (Get-IbrPropertyText $_ 'payloadId') -eq $payload }) | Select-Object -First 1
        $body = ConvertTo-IbrPolicySetItemBody -Item $item
        if ($null -eq $existing) { $added.Add($body); continue }
        if ((& $text $item) -ceq (& $text $existing)) { continue }
        $body | Add-Member -NotePropertyName 'id' -NotePropertyValue (Get-IbrPropertyText $existing 'id') -Force
        $updated.Add($body)
    }
    $kept = @($wantedItems | ForEach-Object { Get-IbrPropertyText $_ 'payloadId' })
    $deleted = @($currentItems | Where-Object { (Get-IbrPropertyText $_ 'payloadId') -notin $kept } | ForEach-Object { Get-IbrPropertyText $_ 'id' })
    if ($added.Count + $updated.Count + $deleted.Count -eq 0) { return $null }
    return [pscustomobject][ordered]@{ addedPolicySetItems = $added.ToArray(); updatedPolicySetItems = $updated.ToArray(); deletedPolicySetItems = [string[]]$deleted }
}

Register-IbrAdapter -Name 'PolicySet' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        $index = 0
        foreach ($entry in @(Get-IbrObjectPropertyOrDefault $Item.Body 'items' @() | Where-Object { $null -ne $_ })) {
            $kind = Get-IbrPolicySetItemKind -Item $entry
            if ($kind) { Add-IbrExportReference -Item $Item -Kind $kind -Path ('items[{0}].payloadId' -f $index) -Id (Get-IbrPropertyText $entry 'payloadId') }
            else { Add-IbrExportWarning -Item $Item -Message ('Item {0} of the policy set has a type the tool does not know ({1}): the policy set can be read, not restored.' -f $index, (Get-IbrPropertyText $entry '@odata.type')) }
            $index++
        }
    }
    PlanCheck = {
        param($Envelope, $Type, $Context)
        if ($Context.Action -notin 'Create', 'Update') { return }
        $index = 0
        foreach ($entry in @(Get-IbrObjectPropertyOrDefault $Envelope.object 'items' @() | Where-Object { $null -ne $_ })) {
            $path = 'items[{0}].payloadId' -f $index
            if (-not (Get-IbrPolicySetItemKind -Item $entry)) { [pscustomobject]@{ kind = 'Block'; message = ('The policy set holds an item the tool does not know ({0}). Nothing is written.' -f (Get-IbrPropertyText $entry '@odata.type')) } }
            elseif (@($Envelope.ibr.references | Where-Object { [string]$_.path -eq $path }).Count -eq 0) { [pscustomobject]@{ kind = 'Block'; message = ('The backup does not say which object the item {0} of the policy set points to (backup made before the restore of policy sets). Back it up again.' -f $index) } }
            $index++
        }
    }
    UpdateOverride = {
        param($Body, $Envelope, $Type, $Context)
        $current = Get-IbrTargetObjectState -Type $Type -EndpointPath $Context.EndpointPath -TargetId $Context.TargetId
        if ($null -eq $current) { throw 'The target object no longer exists.' }
        $change = Get-IbrPolicySetItemChange -Wanted $Context.Object -Current $current.Body
        $own = Copy-IbrJsonValue $Body
        $own.PSObject.Properties.Remove('items')
        $uri = Get-IbrItemUri -EndpointPath $Context.EndpointPath -Id $Context.TargetId
        [void](Invoke-IbrGraphRequest -Method PATCH -Uri $uri -Api ([string]$Type.api) -Body $own -Step ('Update {0} {1}' -f $Type.key, $Context.TargetId))
        if ($null -ne $change) { [void](Invoke-IbrGraphRequest -Method POST -Uri ($uri + '/update') -Api ([string]$Type.api) -Body $change -Step ('Items {0} {1}' -f $Type.key, $Context.TargetId)) }
    }
    PreviewWrites = {
        param($Object, $Root, $TargetId, $Type, $Context)
        if ($Context.Operation -ne 'Update') { return }
        if ($null -ne (Get-IbrPolicySetItemChange -Wanted $Object -Current $Context.CurrentObject)) { return ('POST {0}/{1}/update' -f $Root, $TargetId) }
    }
}
