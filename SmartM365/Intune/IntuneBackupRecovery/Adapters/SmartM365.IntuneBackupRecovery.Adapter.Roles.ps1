<#
.SYNOPSIS
    Intune roles adapter (backup only). The assignments listed under a role are of the base type,
    without members nor scope tags: each one is read again by its id. A failed read fails the role,
    so that a role is never saved as whole without the members of its assignments.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
Register-IbrAdapter -Name 'Roles' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        $assignments = [Collections.Generic.List[object]]::new()
        foreach ($listed in @(Get-IbrObjectPropertyOrDefault $Item.Body 'roleAssignments' @() | Where-Object { $null -ne $_ })) {
            $id = Get-IbrPropertyText -InputObject $listed -Path 'id'
            if (-not $id) { throw ("[{0} {1}] A role assignment has no id." -f $Type.key, $Item.SourceId) }
            $full = Invoke-IbrGraphRequest -Method GET -Uri (Get-IbrItemUri -EndpointPath '/deviceManagement/roleAssignments' -Id $id) -Api ([string]$Type.api) -Step ('{0} {1} assignment {2}' -f $Type.key, $Item.SourceId, $id)
            if ($null -eq $full -or $null -eq $full.PSObject.Properties['members']) { throw ("[{0} {1}] Graph did not return the members of the role assignment {2}." -f $Type.key, $Item.SourceId, $id) }
            $full.PSObject.Properties.Remove('@odata.context')
            $assignments.Add($full)
        }
        $Item.Body | Add-Member -NotePropertyName 'roleAssignments' -NotePropertyValue $assignments.ToArray() -Force
    }
}
