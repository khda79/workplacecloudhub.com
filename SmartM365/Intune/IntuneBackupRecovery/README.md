# Smart Intune Backup & Recovery

PowerShell 7/WPF tool that backs up the Intune configuration of a Microsoft 365 tenant through Microsoft Graph and restores it, fully or partially, to the same tenant or to another one. One engine serves the windows and the command line, and an offline viewer browses the saved backups.

> **Version 1.1.0. Try a restore on a test tenant first.** Every feature is tested offline against a simulated tenant (Pester suite and a scripted GUI scenario). The restore of 38 types was also tested on a Microsoft 365 test tenant with fictitious objects only, with version 0.3.0, then with the engines of 1.0.0 and 1.1.0: each of the 41 types shows its own validated level (21 `Full`, 17 `Partial`, 3 `ExportOnly`, 0 `None`). The types at `ExportOnly` are saved but not restored (6, 32), or restored only in validation mode, on a profile marked `Environment=Test` (28, for its assignments). For apps with content (Win32, MSI, MSIX, macOS, iOS and Android line-of-business), the package is saved only when you ask for it and provide the original file: a missing app is then created again with it. Without a saved package, the app is never created and only its assignments are restored, on an app already published in the target. Read the levels and their criteria in [COVERAGE-MATRIX.md](Docs/COVERAGE-MATRIX.md) and the [limits](Docs/RELEASE-NOTES-1.1.0.md#limits) before a restore.

The application is standalone: copy the `IntuneBackupRecovery` folder anywhere and it runs without any other file from this repository.

## Features

- **Backup** of 41 Intune object types (configuration, compliance, Settings Catalog, administrative templates, endpoint security, scripts and remediations, update rings, enrollment, apps and app protection, filters, scope tags, roles, company portal, tenant settings...) with their assignments, read only. Every file is hashed (SHA256) in a manifest; values hidden by Graph are listed as missing secrets.
- **Encryption**: optional AES-256-GCM archive (`.ibrenc`) protected by a password (PBKDF2-HMAC-SHA256, 600,000 iterations, random salt) or by a certificate (no password to keep, for scheduled backups). Archives are authenticated chunk by chunk before anything is extracted.
- **Include secrets** (off by default, encrypted backups only): stores the secret values Graph really returns, today the encrypted OMA-URI values of custom profiles. Microsoft asks for the permission `DeviceManagementConfiguration.ReadWrite.All` to return them: with read permissions only, the backup says that they are missing. They never appear in the window, the logs or the reports.
- **App packages** (off by default, encrypted backups only): keeps the original `.intunewin`, MSI, MSIX, PKG, DMG, IPA and APK files next to the backups, each one encrypted and saved once, then creates a missing app again with its file. Microsoft Graph never gives a package back in a usable form: you provide the folder that holds the files you published. See [App packages](#app-packages).
- **Backup viewer**: a separate window, offline and read only, to browse a saved backup in an order close to the Intune admin center: menu, objects, properties, assignments, scope tags, references, JSON, and the health of the backup. Recognized secret values are never shown; scripts and custom values are hidden until you ask for them.
- **Compare two backups**, offline, in the viewer: objects added, removed and changed, with the two values side by side, the assignments, and a report without any value.
- **Explorer**: backup list, integrity check (damaged, missing or added files; the manifest is not signed, so it is not a proof against a deliberate change), search and filters, object detail (JSON, references, assignments, notes).
- **Restore** to the same tenant or another one, after a reviewed plan:
  - modes `MissingOnly`, `MissingAndUpdate`, `Copy` (new objects with a suffix) and `AssignmentsOnly`; assignments `Merge` or `Replace`;
  - dependency order (scope tags and filters first, references rewritten to the target ids);
  - groups mapped by name, never created; ambiguous matches block the object; an editable mapping file pins any choice;
  - confirmation by typing the target tenant id, plus a production confirmation for `Environment=Production`;
  - terms of use accepted before each write, in addition to these confirmations;
  - seal of each run: a run folder changed after the tool wrote it is never resumed nor rolled back;
  - snapshot of every object changed, journal of every write, resume after an interruption (same checks, preview and confirmations as a first restore);
  - post-restore validation: each object read back and compared (Verified, Partial with documented limits, Failed).
- **Rollback** of a restore run, fully or operation by operation, from its journal.
- **Compare** two backups, or a backup with the live tenant: same, changed (paths of the differences), added, removed. Reports contain no property values.
- **Scheduled backups** from the command line with a certificate (application sign-in, **read only** by design), integrity check, retention and exit codes for monitoring.
- **Demonstration mode**: two simulated tenants (Contoso, Fabrikam) from anonymized data; nothing leaves the computer.
- **Logging**: every line starts with `yyyy-MM-dd HH:mm:ss`, in the log panel (exportable) and in the log file.

What it does not do: the package of an app cannot be downloaded from Intune, and the content of an app that already exists is never changed; store apps (Apple VPP, managed Google Play, Enterprise App Catalog) have no file to keep; secrets Graph never returns (Wi-Fi keys, certificate passwords, Settings Catalog secret settings) cannot be backed up; groups are never created; imported ADMX files are never restored; an object or a reference whose name differs only by letter case or outer spaces is blocked until you choose it in the mapping file; a policy that uses a reusable setting is restored to another tenant only with this setting, or when the target already has it (see the [limits](Docs/RELEASE-NOTES-1.1.0.md#limits)); nothing in the target is deleted except, on an explicit rollback, the objects the run created.

## Terms of use

Read [TERMS-OF-USE.md](TERMS-OF-USE.md). The application is provided as is, without warranty; whoever runs a restore, a resume or a rollback is responsible for its result. **Backup and restore** shows the terms the first time it is opened and again when their version changes, then asks for a tick before each restore, resume and rollback. On the command line, `Restore` and `Rollback` need `-AcceptTermsOfUse`; a backup, a comparison, a plan and a dry run do not. The acceptance is kept for the Windows user, in `%LOCALAPPDATA%\SmartM365\IntuneBackupRecovery\terms-of-use.json`; nothing is sent. The license is the GPL-3.0-only and these terms do not restrict it.

## Requirements

- Windows with **PowerShell 7.5 or later** (7.6 LTS recommended). The launchers use `%ProgramFiles%\PowerShell\7\pwsh.exe`.
- `Microsoft.Graph.Authentication` 2.35.1 or later: `Install-Module Microsoft.Graph.Authentication -Scope CurrentUser`. Not needed for the backup viewer nor for the demonstration.
- An Intune role that can read (backup) or change (restore) the configuration, for delegated sign-in.
- Pester 5 or later for the tests only.

## Quick start: demonstration

```powershell
.\Start-SmartM365-IntuneBackupRecovery-Demo.cmd
```

The home window opens with **Demonstration mode** ticked. Open **Backup and restore**, connect to **Demo-Contoso**, back up (try a password and Include secrets), open the backup in **Backups**, compare it with the tenant, disconnect, connect to **Demo-Fabrikam** with write permissions, build a plan in validation mode, run the restore, then roll it back from **Runs**. Backups and runs go to a temporary folder deleted when the window closes.

To try the backup viewer, open **Backup viewer** from the same home window: it shows three fictional backups, one encrypted (its password is written in the window).

## Configuration

Copy nothing: the first start creates `SmartM365-IntuneBackupRecovery.config.json` from the template (it is ignored by Git and keeps your values when new keys are added).

| Section | Key | Meaning |
| --- | --- | --- |
| `Tenants.<name>` | `TenantId` | Tenant GUID or primary domain |
| | `AuthMode` | `Delegated` (an administrator signs in; needed for restore) or `Certificate` (application, read only) |
| | `AllowCertificateWrite` | `false`. `true` lets a certificate profile of a **test** tenant write in the live validation campaigns only (see [Tools/LiveValidation](Tools/LiveValidation/README.md)); refused for a Production, BackupOnly or delegated profile |
| | `DelegatedSignIn` | `Auto`, `Browser` (recommended, needs `ClientId`), `Wam`, `DeviceCode` (CLI) |
| | `ClientId`, `CertificateThumbprint` | Your app registration; the certificate is in `CurrentUser\My` or `LocalMachine\My` |
| | (sign-in option) | Even with an app registration, you can sign in with your own account: **Interactive sign-in** next to the tenant in the window, `-InteractiveSignIn` on the command line (with `-UseDeviceCode` if needed). The application id and the certificate are then not used; the tenant may ask an administrator to approve the Microsoft Graph Command Line Tools application. The other rules of the profile stay: a BackupOnly tenant is never written, a Production restore asks the same confirmations |
| | `CertificateExpiryWarningDays` | Warning before the sign-in certificate expires (30) |
| | `Environment` | `Test` or `Production` (default when missing: `Production`) |
| | `Usage` | `BackupAndRestore` (default) or `BackupOnly`: a backup source that is never written (read-only Graph session whatever the sign-in, no write permission requested, no plan, restore or rollback) |
| | `RequireEncryption` | `true` refuses every unencrypted backup of this tenant, without exception |
| | `BackupEncryption` | Default encryption of this tenant's backups (`None`, `Password`, `Certificate`); empty = `Backup.Encryption`, or `Password` for a Production profile when that is `None` |
| | `IntuneServiceRelease` | Optional. Intune service release of this tenant (4 digits, Tenant status page of the Intune admin center, for example `2611`), written in the manifest of its backups (source `Manual`) and compared with a backup restored to it; empty = `Unknown`. No Graph API returns it |
| | `IntuneServiceReleaseCheckedUtc` | Optional date (`yyyy-MM-dd`) when `IntuneServiceRelease` was read on the Tenant status page; recorded as the detection date. Without it, the date of the backup or plan |
| | `Description` | Free text shown in the window when the profile is selected |
| `Paths` | `BackupRoot`, `RunRoot`, `PackageStore`, `LogDirectory` | By default in `SmartM365\IntuneBackupRecovery` of your Documents folder (`{{MyDocuments}}`). A configuration that already has its own folders keeps them. Backups, packages and restore runs must be outside the tool folder. When Windows synchronizes Documents with OneDrive, these files are synchronized too: encrypt the backups, or choose another folder. An encrypted backup writes its clear working files in the temporary folder of Windows only, then removes them: leave there the space of the backup. The run folders hold the state of the objects before a restore in clear text, even when the backup is encrypted: set `RunRoot` outside OneDrive if they must stay on this computer |
| `Backup` | `Encryption` | `None`, `Password` or `Certificate` |
| | `EncryptionCertificateThumbprint` | Certificate that protects certificate archives |
| | `IncludeSecrets` | `false` by default; needs encryption |
| | `Retention.KeepLast`, `Retention.KeepDays` | `0` turns a rule off |
| `Restore` | `Mode`, `AssignmentMode`, `CopySuffix` | Defaults of the restore options |

### Backups without encryption

Encryption is recommended. You can choose `None`, for a Production tenant too: the window shows the risks and starts only once you accept them, for each backup. On the command line, a Production tenant needs `-Encryption None -AcceptUnencryptedBackup`; a scheduled task needs the same switch. A Production tenant is encrypted by default, and `RequireEncryption` set to `true` still refuses any unencrypted backup. Secrets and app packages are saved only with an encrypted backup.

### App packages

1. Put the files you published in Intune in one folder: `.intunewin` (the file made for the upload, not the setup), `.msi`, `.msix`, `.appx` or their bundles, `.pkg`, `.dmg`, `.ipa`, `.apk`. Subfolders are read too.
2. **Backup** tab: tick **Save the packages of the apps** and choose this folder. On the command line: `-IncludePackages -PackageSource <folder>`. The backup must be encrypted.
3. The result says for each app whether its package is saved, and which file is missing. The next backups use the package library: a file already saved is not needed again.
4. **Restore** tab: tick **Create missing apps with their saved package**, or add `-IncludePackages` to `-Action Plan` and `-Action Restore`. The dry run checks each package completely. An existing app is never replaced.
5. `-Action VerifyPackages -BackupPath <backup>` checks the saved packages again at any time.

A Win32 file is recognized by its content, the others by the id, the version and the exact size. A DMG, and a PKG that does not name the main app, are recognized by their name and exact size only: the tool asks you to check them. The signature is checked for MSI and MSIX files only. Copy the package library (`Paths.PackageStore`) with your backups: a backup alone does not hold the packages.

### Permissions

Backup needs the read permissions of the backed-up types (`DeviceManagementConfiguration.Read.All`, `DeviceManagementApps.Read.All`, `DeviceManagementServiceConfig.Read.All`, `DeviceManagementRBAC.Read.All`, `DeviceManagementScripts.Read.All`, `DeviceManagementManagedDevices.Read.All`) and `Group.Read.All` for the group names. The command line requests only those of the selected types; the window requests the read permissions of every type at sign-in. Restore and rollback add the matching `ReadWrite.All` permissions, only when you tick **Write permissions** (window) or run `Restore`/`Rollback` (command line), and only with a delegated sign-in. `-Action ListTypes` and the **Backup** tab show the permissions per type; `-ValidateOnly` prints them without connecting.

For the window, use `DelegatedSignIn=Browser` with your own app registration (public client, redirect URI `http://localhost`, delegated permissions above, admin consent). For scheduled backups, create a separate app registration with a certificate credential and **application read permissions only**: the window and the command line refuse any write with a certificate sign-in, and the tool warns when the application holds write permissions.

### Several tenants

Declare one profile per tenant under `Tenants` and pick it with `-Tenant <name>` or in the **Tenant** list of the window (its tooltip shows the environment, the role and the sign-in; **Write permissions** is available only for profiles that can be restored to). A typical pair:

```json
"Tenants": {
  "prod": { "TenantId": "<GUID>", "AuthMode": "Certificate", "ClientId": "<app id>", "CertificateThumbprint": "<thumbprint>", "Environment": "Production", "Usage": "BackupOnly", "RequireEncryption": true, "BackupEncryption": "Password" },
  "test": { "TenantId": "<test>.onmicrosoft.com", "AuthMode": "Delegated", "DelegatedSignIn": "Auto", "Environment": "Test", "Usage": "BackupAndRestore" }
}
```

The tool is self-contained: it reads only its own folder and configuration file, and needs nothing but PowerShell 7 and `Microsoft.Graph.Authentication`. Copy the folder to another computer, start it once to create the configuration, then fill in the profiles (and import the sign-in certificate for a certificate profile).

## Windows

| Launcher | What it opens |
| --- | --- |
| `Start-SmartM365-IntuneBackupRecovery.cmd` | Home: choose **Backup and restore**, **Backup viewer** or **Compare two backups**, with or without demonstration data |
| `Start-SmartM365-IntuneBackupRecovery-Demo.cmd` | The same home window, with **Demonstration mode** already ticked |

Each window runs in its own process: closing the home window never stops a backup or a restore.

### Backup and restore

| Tab | What you do |
| --- | --- |
| **Backup** | Choose the types (Target and Validated support levels shown), the folder, the encryption and Include secrets; start the backup. A window shows the step in progress and the steps left; the backup goes on when it is hidden |
| **Backups** | List, verify, open and explore backups; select one backup and **Compare** with the connected tenant, or two backups to compare them |
| **Restore** | Options, plan (with the reason of every skipped or blocked object), mapping (save a mapping file to pin choices), target tenant confirmation, terms of use, restore, result and report |
| **Runs** | Restore runs, report, resume, rollback of the selected operations, export and import of the restore register |

### Backup viewer

The viewer has no sign-in and no restore button, refuses every Graph request and never changes a backup. Choose a backup in the list, or a folder or an `.ibrenc` file; the engine checks its integrity (and asks for the password or finds the certificate), then the window shows:

| Area | What you see |
| --- | --- |
| **Overview** | Tenant, date, status and result of each type |
| **Backup health** | Damaged, missing or added files, failed types, missing secrets, known limitations |
| Menu | Devices, Apps, Endpoint security, Tenant administration, with the number of objects |
| Object | Overview, properties, assignments, scope tags, references (with a link to the other object), JSON |

- Recognized secret values are removed before anything is shown. A secret typed in a free text field (a name, a description) cannot be recognized.
- Scripts, OMA-URI values and app configuration values are replaced by a short text until **Show content** is ticked: check who can see your screen first.
- An encrypted backup is read in memory: no decrypted file is written. Only an archive larger than 512 MB is extracted to a temporary folder while it is opened. When such an opening was interrupted, the viewer reports the folder left behind; it can be removed after 24 hours, with a confirmation.
- Keys: Ctrl+F search, Esc clear the search, F5 read the list of backups again, Enter open the selected line.

### Compare two backups

Open it from the home window, or with **Compare two backups...** in the viewer. The older backup goes first; the two last backups of the same tenant are proposed. Each encrypted backup asks for its own password.

- The menu shows the number of differences by type. The list shows the differences only; **All objects** and **Same** show the rest.
- An object is matched by its id, then by its name when that name is unique on both sides: a renamed object stays one line, and backups of two tenants can be compared.
- For each object: the properties and the assignments that differ, first and second value side by side. **Show unchanged** adds the others; **Show content** shows scripts and custom values.
- A secret value is never shown. When both backups hold it, the tool says whether it changed.
- An object that could not be read is `Not compared`, never `Same`. A backup that is incomplete is reported: an object that was not saved looks added or removed.
- **Save report...** writes an HTML and a JSON file in the folder you choose, with names and property paths, without any value. The viewer never writes in a backup.

## Command line

```powershell
# Read only
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Backup -Tenant test
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Backup -Tenant test -Domain Scripts,Compliance -Encryption Password -IncludeSecrets
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Backup -Tenant test -Encryption Password -IncludePackages -PackageSource 'D:\Packages'
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Verify -BackupPath 'D:\Backups\<tenant>\20261218-100000.ibrenc'
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Compare -Tenant test -BackupPath 'D:\Backups\<tenant>\20261218-100000'
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Compare -BackupPath <older> -CompareWith <newer>
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Plan -Tenant test -BackupPath <backup> -Mode MissingOnly

# Writes (delegated sign-in only)
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Restore -Tenant test -BackupPath <backup> -ConfirmTenant <target tenant id> -AcceptTermsOfUse -AllowUnvalidatedTypes
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Restore -Tenant test -ResumeRunFolder <run folder> -ConfirmTenant <target tenant id> -AcceptTermsOfUse
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Rollback -Tenant test -RunFolder <run folder> -ConfirmTenant <target tenant id> -AcceptTermsOfUse
```

A run made before 1.0.0, by another Windows account or on another computer has no seal that can be checked: after checking its folder, add `-AcceptUnsealedRun` to resume it or roll it back.

Restores made from two computers: export the restore register on the first one and import it on the second one before the next restore, so that the same objects are not created twice. The password is asked; no connection is made.

```powershell
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action ExportRegister -Tenant test -RegisterPath <folder>
pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action ImportRegister -Tenant test -RegisterPath <file.ibrreg>
```

`-ValidateOnly` checks the configuration, the profile, the certificates and the inputs without connecting. A password archive asks for its password (or takes `-ArchivePassword` as a `SecureString` from a script); a certificate archive finds its certificate in the store.

| Exit code | Meaning |
| --- | --- |
| 0 | Success (Complete or CompletedWithWarnings; no difference for Compare) |
| 2 | Backup Incomplete, verification failed, differences or objects not compared found by Compare, restore or rollback with errors |
| 3 | Sign-in or certificate failure (missing, expired, no private key, wrong tenant) |
| 4 | Encrypted archive failure (wrong password or certificate, damaged archive) |
| 1 | Any other error (configuration, safety check refused) |

### Scheduled backup

1. App registration with a certificate credential and application **read** permissions, admin consent.
2. Tenant profile `scheduled` with `AuthMode=Certificate`, `ClientId`, `CertificateThumbprint`; `Backup.Encryption=Certificate` with `EncryptionCertificateThumbprint`; `Backup.Retention` as needed.
3. Check it: `-Action Backup -Tenant scheduled -ValidateOnly`.
4. Task Scheduler, run as the account that holds both certificates, whether the user is logged on or not:

```text
"C:\Program Files\PowerShell\7\pwsh.exe" -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "<folder>\SmartM365-IntuneBackupRecovery.ps1" -Action Backup -Tenant scheduled
```

Monitor the exit code: 3 usually means a certificate to renew; the log warns 30 days before.

## Restore safety

- Every restore starts with a plan; nothing is written for objects that are Blocked or Skipped, and the reason is shown.
- The target tenant id must be typed; a Production profile needs a second confirmation.
- Types not validated on a real tenant are written only in validation mode on a `Test` profile.
- A `BackupOnly` profile is never a restore target: plan, restore and rollback are refused before any connection.
- Every change is journaled with a snapshot; a run can be resumed or rolled back.
- A rollback deletes only an object the run created: the plan and the journal must agree, and the real object, read again just before the deletion, must have the expected id, type, name and (when Graph returns it) creation date. The state files are read only from the `snapshot` folder of the run. Any difference stops the operation; an object renamed since the restore is kept, to be deleted by hand.
- A rollback asks for the same confirmations as a restore (typed target tenant id, Production confirmation), and the window stops when the run or the tenant changed since the dry run.
- After a rollback each operation is verified by reading the target again. The journal keeps the operation and its verification apart: a delete that succeeded stays `ROLLBACK_CREATE Succeeded`, and a verification that fails or cannot read the target is recorded as `VERIFY_ROLLBACK_CREATE Failed`, never as a failed delete.
- A deleted object counts as absent when Graph answers HTTP 404, or HTTP 400 with the exact error code `ResourceNotFound` on the read of that object by its id (Intune answers so just after a configuration policy is deleted). Any other HTTP 400, a read of a child collection or another id, and every write stay real errors.
- When a later read-only check confirms a rollback whose verification failed, `Add-IbrRollbackReconciliation` appends one `VERIFY_ROLLBACK_* Verified` entry that names the failed one (`reconciles`); existing entries are never changed and the failure stays in the journal. `Get-IbrRollbackVerificationState` reads, from the journal only, the state of each rolled back operation: rollback result, last verification, failed verifications and reconciliation.
- Restored objects are read back and compared; limitations (for example a secret Graph does not return) are listed per object.
- Content that Microsoft Graph never returns is a known limitation, not a backup: imported ADMX files are saved as metadata only (Graph does not give the uploaded ADMX and ADML files back). **Keep the original ADMX and ADML files separately.** Such objects make the backup `CompletedWithWarnings`, never `Complete`, are shown in the window and by `-Action Verify`, and are never restored automatically.

## Tests

```powershell
pwsh -NoProfile -File .\Tests\SmartM365-IntuneBackupRecovery-RunTests.ps1
pwsh -NoProfile -STA -File .\UI\SmartM365-IntuneBackupRecovery-GUI.ps1 -Demo -SmokeTest
pwsh -NoProfile -STA -File .\UI\SmartM365-IntuneBackupRecovery-Viewer.ps1 -Demo -SmokeTest
pwsh -NoProfile -STA -File .\UI\SmartM365-IntuneBackupRecovery-Home.ps1 -Demo -SmokeTest
```

The tests never call Microsoft Graph: a simulated tenant serves anonymized fixtures. The runner prints the number of tests, passed, failed and skipped, and writes it with the tool version and the date to `%LOCALAPPDATA%\SmartM365\IntuneBackupRecovery\TestResults\pester-summary.json`; its exit code is the number of failed tests. The documents give no fixed test count: read the generated result. The smoke test of each window runs its demonstration scenario through the same functions as the buttons and exits 0 only when it ended as expected; the one of the home window opens the two others.

### Live validation

The restore of the 38 types at `Full` or `Partial` was tested on a Microsoft 365 test tenant with fictitious objects, for the operations that apply to each type: creation, update, assignments, mapping to the target ids, a second run that writes nothing, rollback, then a new read of the tenant. [COVERAGE-MATRIX.md](Docs/COVERAGE-MATRIX.md) gives the criteria and the level reached by each type; the catalog summarizes the evidence (`validationEvidence`).

`RolledBack` and `AlreadyRolledBack` are read from the journal: they do not prove that an object is gone. The proof is a new read of the tenant.

To run your own scenarios on a test tenant, use the guarded tools of [Tools/LiveValidation](Tools/LiveValidation/README.md) (restore, rollback, read-only verification).

## Documentation

- [RELEASE-NOTES-1.1.0.md](Docs/RELEASE-NOTES-1.1.0.md): support levels, what changes in this version, and every known limit.
- [ARCHITECTURE.md](Docs/ARCHITECTURE.md): design, catalog, adapters, formats, journal, encryption, security.
- [COVERAGE-MATRIX.md](Docs/COVERAGE-MATRIX.md): every type with its target and validated support levels, the validation criteria, permissions and restore notes.
- [RELEASE-NOTES-1.0.0.md](Docs/RELEASE-NOTES-1.0.0.md): the first stable version.
- [RELEASE-NOTES-0.4.0.md](Docs/RELEASE-NOTES-0.4.0.md) and [RELEASE-NOTES-0.3.0.md](Docs/RELEASE-NOTES-0.3.0.md): the two previews.
- [Tools/LiveValidation](Tools/LiveValidation/README.md), [Tools/GlobalCampaign](Tools/GlobalCampaign/README.md), [Tools/TestPrerequisites](Tools/TestPrerequisites/README.md): validation tools for a test tenant.

Demo captures for the website and presentations are generated locally with `Release\SmartM365-IntuneBackupRecovery-New-DemoAssets.ps1` into the Git-ignored `DemoAssets` folder (fictional data only).

Author: [WorkplaceCloudHub](https://workplacecloudhub.com/) - https://github.com/khda79/workplacecloudhub.com
