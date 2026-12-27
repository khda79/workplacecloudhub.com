# Smart Intune Backup & Recovery 0.3.0 (preview)

Release date: to be set at publication. First public preview.

Smart Intune Backup & Recovery backs up the Intune configuration of a tenant through Microsoft Graph and restores it, fully or partially, to the same tenant or to another one. PowerShell 7 window and command line, one engine.

## Preview status

Use this preview on test tenants.

Every feature is tested offline against a simulated tenant: a Pester suite (the runner prints and writes the result it obtained) and a scripted GUI scenario (encrypted backup, comparison, cross-tenant restore, rollback). The restore of 27 types was also tested on a Microsoft 365 test tenant with fictitious objects only, each write preceded by a dry run and limited to the planned requests.

| Validated level | Object types |
| --- | --- |
| `Full` (13) | scope tags (1), administrative templates with built-in definitions, imported ADMX excluded (5), Windows Update rings (7), feature update profiles (8), quality update policies, hotpatch (10), compliance scripts (14), Windows PowerShell scripts (18), macOS shell scripts (19), remediations (20), macOS custom attributes (21), app categories (25), app protection policies (29), managed app configurations (31) |
| `Partial` (14) | assignment filters (2), device configurations (3), Settings Catalog policies (4), expedited quality updates (9), driver update profiles (11), compliance policies, classic (12) and Settings Catalog (13), notification message templates (15), endpoint security policies (16), Windows Autopilot deployment profiles, user-driven Microsoft Entra join (22), Enrollment Status Pages, included groups only (24), apps without content (26), apps with content, assignments only, never the app nor its package (27), app configurations for managed devices, iOS key and value form (30) |
| `None` (5) | imported ADMX files (6), endpoint security intents (17), Autopilot device preparation (23), store-synced apps (28), Windows Information Protection (32) |

The criteria of each level are in [COVERAGE-MATRIX.md](COVERAGE-MATRIX.md). Types without a validated level are restored only in validation mode, on a profile marked `Environment=Test`; types 6 and 32 are never restored.

## Backup

- 32 Intune object types with their assignments, read only, with a SHA256 manifest and an integrity check. A file that is not in the manifest is refused. The manifest is not signed: the check is not a proof against a deliberate change of the files and the manifest together.
- Intune service release in the manifest (schema 3): `intuneServiceRelease`, `intuneServiceReleaseSource` (Graph, Manual or Unknown), `intuneServiceReleaseDetectedAtUtc`, `intuneServiceReleaseStatus` (Available or Unknown). No documented Graph API returns it: optional manual entry (`-IntuneServiceRelease`, tenant profile `IntuneServiceRelease`, GUI field), `Unknown` otherwise; shown in the backup list. A restore compares the backup and target releases and warns on a difference without blocking. Older backups are read as `Unknown`.
- Values hidden by Graph are listed per object as missing secrets.
- An object created by a restore in the last 24 hours that the list of its type does not show yet is read by its id and backed up; when it cannot be read or checked, the backup is `Incomplete`.
- Optional AES-256-GCM encrypted archive (`.ibrenc`): password (PBKDF2-HMAC-SHA256, 600,000 iterations, random salt; never stored) or certificate (RSA-OAEP). Every chunk is authenticated before anything is extracted.
- Include secrets (off by default, encrypted backups only): stores the encrypted OMA-URI values Graph returns. Values never appear in the window, the logs or the reports.

## Restore

- Same tenant or another tenant, from a reviewed plan: `MissingOnly`, `MissingAndUpdate`, `Copy`, `AssignmentsOnly`; assignments merged or replaced.
- Dependency order and reference rewriting; groups mapped by name, never created; editable mapping file.
- Target tenant confirmation, production confirmation, snapshot, journal, resume, post-restore validation, report.
- **Change preview** (plan and restore, GET only): for each object to update or assign, the properties that differ (paths, never values), the assignments added, removed or kept and the Graph writes needed. An object already up to date is not written.
- **Write policy**, from the command line and from the window: during the run only the writes of the plan are accepted; the first other write is refused and stops every later one. Every Graph request is journaled (method, path, outcome).
- **Resume**: same checks as a first restore (saved plan checked again, preview of what is left, setting definitions, write policy), from the command line and from the window, which also asks for the preview, the target tenant id and the production confirmation.
- **Graph addresses**: a request, read or write, leaves only for a Microsoft Graph address of the catalog, whatever a backup, a journal or a Graph answer says.
- **Checks before any write**: every Settings Catalog setting definition, Microsoft template and ADMX definition is read in the target; an unknown or incompatible one blocks the object or stops the restore with nothing written.
- **Recent objects**: Intune lists can lag behind a creation or a deletion. An object that the list does not show yet is found by its id or in the restore journals, so it is not created twice; the same applies to an object chosen in the mapping file, which blocks the plan when it can be neither found nor ruled out; a listed object is read by its id before the plan says it exists. A creation whose outcome is unknown blocks the object until `Add-IbrCreateReconciliation` records what was checked in the tenant.
- **Post-restore validation**: each object is read back and compared. Assignments that Intune shows late are read again (GET only, 5, 10, 15, 30 and 60 seconds); a property difference fails at once.
- **App assignment settings**: a VPN profile id is sent only when that profile is mapped in the target; otherwise the assignment is skipped and reported.
- **Graph errors** name the method, the path, the HTTP status, the Graph error code, the Intune message, the request ids and the names of the properties sent, never their values.

## Rollback

- A run is rolled back fully or operation by operation. `-DryRun` lists the changes and the Graph writes (read only); the window requires this dry run before "Roll back selected", and only its writes are accepted.
- Same confirmations as a restore: typed target tenant id and Production confirmation. The window makes the dry run again just before writing and stops when the run or the tenant changed.
- Only an object created by the run is deleted: the plan, the journal and the real object must agree (id, type, name, creation date when Graph returns it). The dry run and the confirmation show the real name. State files are read only from the `snapshot` folder of the run and must be those of the operation. An object renamed since the restore is kept, to be deleted by hand.
- The dependencies between operations are shown; an incoherent selection is refused before any request.
- Each operation is verified by reading the target again. The journal keeps the operation and its verification apart: a delete that succeeded stays `ROLLBACK_CREATE Succeeded`, a verification that fails is `VERIFY_ROLLBACK_CREATE Failed`.
- An object counts as absent on HTTP 404, or on HTTP 400 with the exact Graph error code `ResourceNotFound` for the read of that object by its id. Any other HTTP 400 is an error.
- `Get-IbrRollbackVerificationState` gives the state of each operation from the journal. `Add-IbrRollbackReconciliation` records, after a read-only check, a rollback whose verification had failed. Append only: existing entries are never changed.
- The statuses `RolledBack` and `AlreadyRolledBack` come from the journal; they do not prove that the object is gone. Check the tenant with a new read.

## Validation tools (test tenant only)

- `Tools\LiveValidation`: guarded restore, rollback and read-only verification, alone or as a campaign with one sign-in. Test profile and tenant id checked, dry run before every write, only the planned writes sent, evidence folder outside the tool folder.
- `Tools\GlobalCampaign`: prepares a campaign of the 32 types with fictitious `IBR-TEST` objects: allow list, registry of the created objects, stop at the first unexpected result, no automatic rollback, safe resume, report per type.
- `Tools\TestPrerequisites`: creates and removes the fictitious groups, filter and scope tag used by the scenarios.
- A campaign never changes a support level.

## Compare, scheduled backups

- Compare two backups, or a backup with the live tenant; reports without property values.
- Command-line backups with a certificate: read-only session, certificate checks (expiry warning), integrity check, retention (`KeepLast`, `KeepDays`) and exit codes 0, 1, 2, 3 (sign-in or certificate) and 4 (archive).
- Several tenant profiles; `Usage=BackupOnly` source profiles (read-only session whatever the sign-in, never restored to) and `RequireEncryption`; backups of a Production profile are always encrypted, other profiles choose their default with `BackupEncryption` (a test tenant can be backed up without a password); the window shows the role of the selected profile. Self-contained folder: PowerShell 7 and `Microsoft.Graph.Authentication` only.

## Limits

- **Creation from a real backup** (every type with a level, except apps with content, never created by the tool): validated on the test tenant with fictitious objects, deleted then created again from a backup that the tool read in Intune. A new object gets a new id. Intune can still list an object after its deletion (at least 20 seconds seen): the object is read by its id before the plan says it exists. If that read fails for another reason, the object is taken as existing and is not created; run the restore again.
- **Content of an assignment** (remediations, type 20; apps, types 26 to 28): when the target already has the assignment with another schedule or other app settings, the difference is shown before any write. `Replace` writes the values of the backup and the rollback puts the previous ones back. `Merge` keeps the values of the target, says so, and the result is `Partial`. The comparison of backups reports it too.
- **Remediation switch** (`runRemediationScript`, type 20): Intune returned `false` for every assignment read on the test tenant, also right after a creation that asked for `true`. A backup made by the tool therefore never holds `true`; the restore of a file that does ends `Failed`: the difference is never ignored. Type 20 is `Full` with this limitation. Whether the remediation script runs was not tested on a device.
- **Microsoft Store (new) apps** (type 26): one app was created on the test tenant. Intune refused its assignments in the same run, because the app was not published yet: the run ends with errors and the app stays without assignment. `AssignmentsOnly` restored them, with their settings, a few minutes later. The update of such an app and its creation from a real backup are not validated.
- **Apps** (type 26): Intune can refuse the assignments of an app it has not published yet. The app is then created without its assignments and the report says so; restore them again with `AssignmentsOnly` once the app is published. An iOS store app was still `processing` 35 minutes after its creation: its assignments and its update are not validated.
- **App relationships** (dependencies and supersedence, type 26): the preview reads them in the target and lists `updateRelationships` only when they differ from the backup; the restore sends that write last. A relationship that is only in the target is kept and reported. A link that belongs to the other app is not sent from this one. They are not undone by a rollback: check them in Intune. Tested offline only: Intune offers relationships for Win32 apps, and no app of type 26 of the test tenant has any. Apps with content (type 27) are not concerned: only their assignments are restored.
- **Microsoft 365 Apps and Microsoft Edge** (type 26): Intune refuses `publisher`, `owner`, `developer` and `officePlatformArchitecture` (Microsoft 365 Apps) and `channel` (Edge) in an update. They are sent on create only; a difference is reported and the app must be deleted and created again. A Microsoft 365 Apps app made from an XML configuration was not tested.
- **Expedited quality updates** (type 9): the release named by the backup must still be offered by Microsoft. The plan does not check it, and the restore of a release removed from the Microsoft catalog was not tested.
- **App configuration for managed devices** (type 30): validated with an iOS store app and the key and value form. Android, the iOS XML form and the effect on a real device were not tested.
- **Not validated, not operational**: the restore of these 5 types is not validated on a real tenant and is refused outside validation mode on a test profile: imported ADMX files (6, metadata only, never restored), endpoint security intents (17), Autopilot device preparation (23), store-synced apps (28, assignments only), Windows Information Protection (32, export only).
- **Names that differ only by letter case or by spaces at the ends** (every type, objects, references and groups): Intune keeps such names apart. The tool no longer takes them as the same: the object or the assignment is blocked, with both names, until the choice is written in the mapping file (`Copy` still creates a new object). Several candidates stay blocked as ambiguous.
- **References inside setting values** (types 4, 13, 16): a policy that points to a Linux compliance script or to a reusable settings group is blocked before any write to another tenant; create it by hand. Reusable settings are not backed up.
- **Certificate links of VPN, wired and some Wi-Fi and SCEP profiles** (type 3): not read by this version. The backup warns and the plan shows a limitation: link the certificates again by hand. No certificate, Wi-Fi or VPN profile was restored on a real tenant.
- **Compliance policies with a notify action** (type 12): not validated with a message template: the template is restored (type 15), but no policy that refers to one was tested on a real tenant.
- Feature update profiles, quality update policies and driver update profiles (types 8, 10, 11): Intune refuses an assignment to all devices ("AllDevicesAssignmentTarget is not supported", seen on the test tenant). An object whose backup holds one is blocked before any write; assign it to groups.
- Quality update policies and driver update profiles (types 10, 11): Intune accepts an assignment filter in the request but does not keep it, so the whole group would be targeted. An object whose backup holds one is blocked before any write, `-SkipUnresolvedAssignments` included. A backup read from Intune cannot hold such a filter; only a hand-made one can.
- Feature update profiles, PowerShell scripts and macOS shell scripts (types 8, 18, 19): Microsoft lists assignment filters as not supported; an assignment with a filter was not tested.
- **Restore risk, missing Microsoft template or definition**: Settings Catalog and endpoint security policies based on a Microsoft template (types 4, 16), administrative templates (type 5): the plan reads each template and ADMX definition in the target. When one is missing (for example retired by Microsoft) or cannot be read, the object is blocked before any write, with the reason; create it by hand. A template replaced by a newer version is only noted: the answer of Intune to a creation on such a template was not tested.
- Administrative templates (type 5): validated with built-in definitions only. A policy that uses an imported ADMX is not validated: its definition keeps the source id, also when the same ADMX is imported in the target, so the policy is blocked in another tenant.
- Compliance scripts (type 14): a script with signature check enforced was not tested.
- Win32 app content (`.intunewin`) is not restored.
- Secrets Graph never returns (Wi-Fi keys, certificate passwords, Settings Catalog secret settings) cannot be backed up.
- The plan, the journal and the state files of a run are not signed: a deliberate change of all of them together is not detected by a rollback. Protect the run folder like the backups.
- Groups are never created in the target.
- Notification message templates (type 15): Intune refuses `defaultLocale` in a creation and `locale` in the update of a translation (HTTP 400); the restore no longer sends them. The default language is the translation marked `isDefault`. Intune does not keep the description. A restore or a rollback never deletes a translation: a language present in the target only stays and the validation says `Failed`. A change of the default language was not tested on a real tenant.
- Autopilot profiles (type 22): `managementServiceAppId` is sent on creation only (Intune refuses it in an update). A name or a description with a hyphen is blocked in the plan. Turning `preprovisioningAllowed` on by an update is refused by Intune. The rollback of a creation removes the assignments made by the restore, checks that they are gone, then deletes the profile, because Intune refuses to delete an assigned profile. If the profile holds any other assignment, or if the run was made before this version, nothing is written and the profile is kept: remove the assignments by hand, then run the rollback again. Not validated on a real tenant: self-deploying profile, hybrid join profile, device name template, missing or ambiguous references, several profiles in one run, resume after an interruption.
- Web links (`webApp`): Intune refuses `appUrl` in an update ("The property 'AppUrl' cannot be patched", seen on the test tenant). The tool sends `appUrl` on create only (catalog `createOnly`); when the backup URL differs from the target, the update leaves the URL as it is, the plan preview and the report say the web link must be deleted and created again, and the result is Partial. The tool never recreates it automatically.
- Enrollment Status Page (type 24): exclusion assignments are refused. On the test tenant Intune accepts an exclusion on this type (HTTP 200) but stores it as an included group, so the excluded devices would be targeted. A page whose backup holds an exclusion is blocked before any write, `-SkipUnresolvedAssignments` included; it is never restored without its exclusion, which would target the same devices.
- App protection policies (type 29): Graph omits `@odata.type` when it lists `iosManagedAppProtections`, so a real backup was blocked at restore. The type is now deduced from the collection when the backup is loaded, in memory only; earlier backups can be restored without being changed.
- App protection policies (type 29): iOS, Android and Windows policies were restored on the test tenant. Not tested: assignment to all users, managed app filter other than Android with the include type. Windows: an update cannot clear `appActionIfUnableToAuthenticateUser` when the target holds a value; the validation reports it.
- Managed app configurations (type 31): not tested: an assignment to all users, and a managed app filter other than iOS with the include type.
- Settings Catalog policies (type 4): a policy that Intune returns in several pages of settings was tested offline only (94 settings came in one answer).
- iOS store apps (`iosStoreApp`): Intune refuses `appStoreUrl` in an update ("The property 'AppStoreUrl' cannot be patched", seen on the test tenant). Same rule as `appUrl` of web links: sent on create only, a different URL is reported and the app must be deleted and created again. The update of an iOS store app is not validated on a real tenant: Intune refuses it while the app is not `published`, and the test apps were still `processing` up to 35 minutes after their creation.
- macOS custom attributes (type 21): Intune refuses `displayName`, `customAttributeName` and `customAttributeType` in any update (HTTP 400, each one alone, test tenant). They are sent on create only; a different attribute type is reported and needs a new object. Graph never returns the attribute name, so it cannot be checked after a restore.
- Apps with content (type 27): assignments only. The app package is never backed up nor restored; the backup keeps the properties, the icon, the rules and the assignments, and the tool never creates, updates or deletes the app. The catalog check refuses any other operation for these apps, whatever the support level, before anything is run. The app must be published first. Intune refuses all the assignments when one has restart settings and the target app does not allow them (restarts suppressed): rebuild the app with the restart behavior of the backup. Not validated on a real tenant: restart settings on an app that allows them, install and deadline times, the uninstall intent, an exclude filter, app types other than Win32, several apps in one run, resume after an interruption.
- Imported ADMX files: Graph does not return the uploaded ADMX and ADML files; the backup keeps their metadata with a known limitation (never `Complete`, never restored automatically). Keep the original files separately.

## Requirements

Windows, PowerShell 7.5 or later (7.6 LTS recommended), `Microsoft.Graph.Authentication` 2.35.1 or later. Try the demonstration first: `Start-SmartM365-IntuneBackupRecovery-Demo.cmd`.

---

Product page: [Smart Intune Backup & Recovery](https://workplacecloudhub.com/tools/smart-intune-backup-recovery/) | More tools: [workplacecloudhub.com/tools](https://workplacecloudhub.com/tools/)
