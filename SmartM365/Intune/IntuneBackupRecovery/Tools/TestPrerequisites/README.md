# IBR-TEST prerequisites (Test tenant only)

Fictitious objects that the restore validation scenarios need in the target Test tenant. They are listed in `SmartM365.IntuneBackupRecovery.TestPrerequisites.json`:
five security groups (two with the same name), one assignment filter that matches no real
device, one scope tag. Every name starts with `IBR-TEST - `. The group `IBR-TEST - Missing`
must not exist: the create script only reports it.

| Script | Does |
| --- | --- |
| `SmartM365-IntuneBackupRecovery-TestPrerequisites-Create.ps1` | Creates the missing objects, records them in the inventory. |
| `SmartM365-IntuneBackupRecovery-TestPrerequisites-Remove.ps1` | Deletes the objects listed in the inventory, and only them. |

## Safety

- The tenant profile must be `Environment=Test`, not `BackupOnly`, `AuthMode=Delegated`.
- `-WhatIf`: sign-in with read permissions only, the plan is shown, nothing is written.
- Writing needs `-ConfirmTenant <tenant id>`, equal to the connected tenant (and to the
  inventory tenant), the write permissions granted, then a confirmation prompt.
- Every created object carries a marker in its description: `IBR-TEST prerequisite [key=...]`.
  A second run reuses the objects with their marker (idempotent). An object with the same
  name without the marker is a conflict: nothing is written.
- Removal reads the inventory, never searches by name, reads each object by id and deletes it
  only if it still has its IBR-TEST name and its marker. Deleted groups stay 30 days in the
  Entra ID deleted items.
- Inventory: `%LOCALAPPDATA%\SmartM365\IntuneBackupRecovery\TestPrerequisites\<tenant id>.inventory.json`
  (`-InventoryPath` to change it), saved after each object. Never commit it.

## Permissions (delegated Microsoft Graph)

| Use | Permissions |
| --- | --- |
| `-WhatIf` | `Group.Read.All`, `DeviceManagementRBAC.Read.All`, `DeviceManagementConfiguration.Read.All` |
| Create, remove | `Group.ReadWrite.All`, `DeviceManagementRBAC.ReadWrite.All`, `DeviceManagementConfiguration.ReadWrite.All` |

The signed-in account also needs directory and Intune roles that allow it: for example Groups
Administrator (or User Administrator) and Intune Administrator. An administrator consents to the
permissions at the first sign-in.

## Usage

```powershell
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery-TestPrerequisites-Create.ps1 -ListObjects
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery-TestPrerequisites-Create.ps1 -Tenant test -WhatIf
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery-TestPrerequisites-Create.ps1 -Tenant test -ConfirmTenant <tenant id>
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery-TestPrerequisites-Remove.ps1 -Tenant test -WhatIf
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery-TestPrerequisites-Remove.ps1 -Tenant test -ConfirmTenant <tenant id>
```

Exit codes: 0 done or plan shown; 2 conflict, skipped or failed object; 3 sign-in; 1 other error.