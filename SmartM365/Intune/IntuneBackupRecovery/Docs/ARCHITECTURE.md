# Smart Intune Backup & Recovery - Architecture

Version: 1.1.0. This document describes the design: engine, windows, catalog, formats, journal and security. The support level of each object type is in [COVERAGE-MATRIX.md](COVERAGE-MATRIX.md), the content of the version and its limits in [RELEASE-NOTES-1.1.0.md](RELEASE-NOTES-1.1.0.md).

## 1. Goals and principles

Smart Intune Backup & Recovery backs up the Intune configuration of a tenant and restores it, fully or partially, in the same tenant or in another tenant.

Principles:

1. **Restore reliability first.** Export is the easy part. The design is driven by restore: dependency order, reference mapping, safety, traceability and verification.
2. **A successful Graph call is not a successful restore.** Every restored object is read back and compared with the backup (post-restore validation).
3. **Honest coverage.** Each type has a validated support level (Full, Partial, ExportOnly). Untested types are never written to a tenant.
4. **Nothing is written without a reviewed plan.** Restore always runs: plan, review, confirmation naming the target tenant, pre-change snapshot, execution, validation, report.
5. **Nothing is deleted automatically.** The tool never deletes an object in the target, except during an explicit rollback of an object it created itself, confirmed object by object.
6. **One engine for the windows and the CLI.** The backup and restore window and the viewer only call the engine modules.
7. **Standalone.** The folder runs when copied anywhere (PowerShell 7, `Microsoft.Graph.Authentication`), like Smart IntunePackager.

### PowerShell version

- **Technical minimum: PowerShell 7.5** (`#Requires -Version 7.5`). The engine parses Graph responses with `ConvertFrom-Json -DateKind String`, a parameter introduced in PowerShell 7.5. Without it, PowerShell converts ISO timestamps to `DateTime` and the saved objects no longer match what Graph returned.
- **PowerShell 7.4 is not supported.** Supporting it would need a separate JSON parser path (for example `System.Text.Json` with dates kept as strings) only for a version whose support ended on 2026-11-10.
- **Recommended: PowerShell 7.6 LTS.** PowerShell 7.4 and 7.5 both reached end of support on 2026-11-10 (they follow .NET 8 / .NET 9); 7.6 LTS is supported until 2028-11-14.
- Windows PowerShell 5.1 is not supported.

## 2. Folder layout

```text
IntuneBackupRecovery/
  Start-SmartM365-IntuneBackupRecovery.cmd        home window
  Start-SmartM365-IntuneBackupRecovery-Demo.cmd   home window with the demonstration mode
  SmartM365-IntuneBackupRecovery.ps1            CLI entry point (-Action Backup|Verify|VerifyPackages|Compare|ListTypes|ValidateCatalog|Plan|Restore|Rollback)
  SmartM365-IntuneBackupRecovery.config.json.template
  README.md, TERMS-OF-USE.md
  UI/
    SmartM365-IntuneBackupRecovery-Home.ps1       home window: backup and restore, viewer, comparison (-Demo, -ValidateOnly, -SmokeTest)
    SmartM365-IntuneBackupRecovery-GUI.ps1        backup and restore window (-Demo, -ValidateOnly, -SmokeTest)
    SmartM365-IntuneBackupRecovery-Viewer.ps1     offline, read-only backup viewer (-Compare, -Demo, -ValidateOnly, -SmokeTest)
    SmartM365.IntuneBackupRecovery.Gui.Theme.ps1    styles, messages, password and terms windows shared by the three windows
    SmartM365.IntuneBackupRecovery.Gui.Masking.ps1  removal of secrets and content from the objects shown
    SmartM365.IntuneBackupRecovery.Viewer.*.ps1     viewer: menu of the 41 types, data, object sheet, comparison and its page, fictional backups
    SmartM365.IntuneBackupRecovery.Demo.ps1       two simulated tenants for the demonstration and the GUI smoke test
    SmartM365.GuiSplash.ps1, WorkplaceCloudHub.ico, WorkplaceCloudHub-lockup-WPF.png
  Modules/
    SmartM365.IntuneBackupRecovery.Core.psm1      config, logging, redaction, JSON files, hashing, path helpers
    SmartM365.IntuneBackupRecovery.Graph.psm1     connection, requests, retry, pagination, permission check
    SmartM365.IntuneBackupRecovery.Catalog.psm1   catalog loading and validation (export and restore blocks)
    SmartM365.IntuneBackupRecovery.Backup.psm1    backup service, manifest, integrity, schema migrations, backup job, retention
    SmartM365.IntuneBackupRecovery.Protection.psm1  encrypted archives (AES-256-GCM, password or certificate)
    SmartM365.IntuneBackupRecovery.Packages.psm1  package library: files of the apps, proof, encrypted copy, upload
    SmartM365.IntuneBackupRecovery.Installers.psm1  original app files (MSI, MSIX, PKG, DMG, IPA, APK): identity, encryption for Intune
    SmartM365.IntuneBackupRecovery.Compare.psm1   comparison of two backups (or a backup and the tenant), reports
    SmartM365.IntuneBackupRecovery.Seal.psm1      seal of the restore runs: key, journal chain, check before a resume or a rollback
    SmartM365.IntuneBackupRecovery.Mapping.psm1   target inventory, match keys, group resolution, mapping file
    SmartM365.IntuneBackupRecovery.Register.psm1  portable restore register: export, checks and import
    SmartM365.IntuneBackupRecovery.Restore.psm1   source loading, plan, dependency order, execution, journal, resume, rollback, report
    SmartM365.IntuneBackupRecovery.Validate.psm1  comparison, post-restore validation status, assignment comparison
    SmartM365.IntuneBackupRecovery.Terms.ps1        terms of use: version, text, recorded acceptance
    Adapters/
      SmartM365.IntuneBackupRecovery.Adapters.psm1          registry, generic export and write paths, hook runner
      SmartM365.IntuneBackupRecovery.Adapter.<Name>.ps1     specialized hooks per family
  Catalog/
    SmartM365.IntuneBackupRecovery.Catalog.json
  Tests/                                        Pester tests and anonymized fixtures
  Tools/GlobalCampaign/                         generator of a validation campaign of the 41 types (Test tenant only)
  Tools/LiveValidation/                         guarded live scenarios on a Test tenant (restore, rollback, read-only verification)
  Tools/RestoreValidation/                      read-only revalidation of a restore run
  Tools/SyntheticBackups/                       fictitious IBR-TEST backups for the validation scenarios (offline)
  Tools/TestPrerequisites/                      IBR-TEST prerequisites of the Test tenant (create, remove, inventory)
  Release/SmartM365-IntuneBackupRecovery-New-DemoAssets.ps1   demo captures of the three windows (-CaptureFolder) into DemoAssets/ (Git-ignored)
  Docs/
    ARCHITECTURE.md, COVERAGE-MATRIX.md, RELEASE-NOTES-<version>.md
```

Backups, journals, logs and mapping files are written outside the tool folder (configurable root) and are never committed.

## 3. Layers

```text
GUI (WPF)  /  CLI  /  Viewer (offline: backup reading and integrity only)
      |
Services:  Backup | Restore (Plan, Execute, Rollback) | Validate | Compare
      |
Dependency graph + reference mapper
      |
Adapters (one per family, same contract)
      |
Graph client (auth, retry, pagination, beta/v1.0)
      |
Microsoft Graph
```

Services never call Graph directly: they go through adapters. Adapters never decide order, mapping or conflict policy: they receive resolved decisions from the services.

## 4. Catalog

The catalog describes each type declaratively. The adapter named in the catalog implements the behaviour. Shortened example:

```json
{
  "catalogVersion": "0.2.0",
  "types": [
    {
      "key": "CompliancePolicy",
      "matrixId": 12,
      "displayName": "Compliance policies",
      "domain": "Compliance",
      "adapter": "Compliance",
      "api": "beta",
      "endpoints": [ { "path": "/deviceManagement/deviceCompliancePolicies" } ],
      "itemRead": true,
      "itemExpand": "scheduledActionsForRule($expand=scheduledActionConfigurations)",
      "assignments": { "path": "assignments" },
      "matchKey": ["displayName", "@odata.type"],
      "secretProperties": [],
      "references": [
        { "path": "roleScopeTagIds[]", "kind": "ScopeTag" },
        { "path": "scheduledActionsForRule[].scheduledActionConfigurations[].notificationTemplateId", "kind": "NotificationMessageTemplate" },
        { "path": "deviceCompliancePolicyScript.deviceComplianceScriptId", "kind": "DeviceComplianceScript" }
      ],
      "readPermissions": ["DeviceManagementConfiguration.Read.All"],
      "writePermissions": ["DeviceManagementConfiguration.ReadWrite.All"],
      "restore": { "update": "PATCH", "bodyChildren": ["scheduledActionsForRule"], "assign": { "method": "Action", "bodyProperty": "assignments" } },
      "restoreLayer": 6,
      "supportTarget": "Full",
      "supportValidated": "Partial",
      "validationEvidence": "2026-12-21, tool 0.3.0, ...",
      "knownLimitations": ["A Mobile Threat Defense connector is required when the policy sets a threat level."]
    }
  ]
}
```

Rules:

- `supportValidated` is the only value used at run time to allow writes. `None` and `ExportOnly` mean restore is refused outside validation mode. A level above them is given only after recorded restore tests on a test tenant that meet the criteria of [COVERAGE-MATRIX.md](COVERAGE-MATRIX.md), in the catalog and in the matrix together.
- An endpoint can return one object instead of a list (`singleton`, tenant settings): the catalog then gives the id and the name that Graph does not return. It is never written: a type that restores other objects marks it as built-in, and its address is never one of the write addresses.
- `itemSelect` names the properties of the item read when Graph returns one of them only on request; `requiredContent` lists the properties without which an object is never saved nor restored; `readReferenced` reads by its id an object that a saved policy uses and that the list of Intune does not show. An object used but not found is a warning; one that cannot be read makes the backup `Incomplete`. All three serve the reusable settings (type 41).
- `references` lists every ID inside the object body that points to another object. This drives the dependency graph and the mapping. Paths use a simple syntax (`a.b[].c`), evaluated by the Core module.
- `secretProperties` lists values that are exported (when Graph allows it) and must be redacted in logs and reports.
- The catalog may restore only the assignments of an app with content (package); its creation is opened only by a saved package that was checked ([Package library](#package-library-include-packages)). The catalog check holds the list of these Graph app types in the code and rejects a catalog that lets any type claiming one of them create, update or delete the app, whatever `supportTarget` and `supportValidated` are. A rejected catalog stops the command line, the window and the tools before any sign-in.
- `knownLimitations` are shown in the plan and turn a post-restore difference into **Partial** instead of **Failed** when the difference is on a documented property.
- The catalog is validated at load time (schema, unique keys, known adapters, reference target types exist). A broken catalog stops the tool.

## 5. Adapter contract

The Adapters module implements the generic paths, driven by the catalog: export (list, item read, children, assignments, side files; a child may declare `perItem` reads, one GET per child value, because Graph refuses a nested `$expand` on a child collection), write body (`ConvertTo-IbrWriteBody` removes generated, read-only, child and link properties), create (`New-IbrTargetObject`: POST, then `childrenAfterCreate`), update (`Update-IbrTargetObject`: PATCH or PUT, children matched by `matchKey`), assignments (`Set-IbrTargetAssignment`: one `assign` action or one request per assignment), read back (`Get-IbrTargetObjectState`) and delete for rollback (`Remove-IbrTargetObject`).

A specialized adapter registers only the hooks it needs:

| Hook | When | Used for |
| --- | --- | --- |
| `AfterItemRead` | backup, after an item is read | flags, navigation references (certificates) |
| `PlanCheck` | plan | limitations or blocking reasons (content not exportable, migrating intents, reference to an object the tool does not map, certificate links not read). Context: `SameTenant`, `Action` |
| `BeforeWrite` | execution, before create or update | default block action, secret settings kept from the target, certificate binds |
| `CreateOverride` | create | `createInstance` from a template |
| `UpdateOverride` | update | compliance scheduled actions, intent settings |
| `AfterWrite` | after create or update | `updateDefinitionValues`, `targetApps`, categories, `setPriority` |
| `Deferred` | after every object exists; returns the request to send, or nothing when the target is already right (`Get-IbrDeferredRequest`, used by the preview, the resume and the run) | app relationships |

The catalog `restore` block of each type declares: `allowedActions`, `update` (PATCH, PUT, Adapter, None), `createPath`, `removeOnWrite`, `removeOnUpdate`, `bodyChildren`, `childrenAfterCreate` (with `matchKey`), `compareIgnore`, `sideWritten` (properties written by a hook, so not compared as missing), `deferredReferencePaths`, `sendOnCreate` (`version` only: a property generated for the other types that Intune requires in the create request of terms and conditions), `createOnly` (top-level properties of one `@odata.type`, of one `settingDefinitionId`, or of every object of the type, sent on create and never in an update; before an update a different value is reported as needing a new object, never recreated by the tool: web link `appUrl`), `omitWhenNull` (top-level properties of one `@odata.type` that Intune returns null and refuses null in a write: left out of create, update and rollback when null), `linkedChildren` (children that are objects of their own, created after their parent in their own collection with a link to it: the assignments of a role; the journal records their ids and the rollback deletes these ones only, any other one keeps the object), `unorderedLists` (lists compared without their order), assignment mode and body property, `assign.action` (name of the Graph action, `assign` by default, `update` for a policy set), `assign.omitEmptyFilter` (filter values left out of a target without filter: company portal), `assign.refusedTargets` (assignments Intune refuses or does not keep as sent, by target type `odataType` or, with `withFilter: true`, for any target that carries a filter: the plan blocks the whole object before any write, and the assignment write refuses them for every caller, resume and rollback included). `Test-IbrRestoreSpec` validates it at load time.

Adapters:

| Adapter | Types | What differs from Generic |
| --- | --- | --- |
| Generic | Scope tags, filters, app categories, update profiles, notification templates, terms, device categories, device cleanup rules, imported ADMX, WIP and tenant settings (export) | - |
| DeviceConfiguration | Template-based profiles, update rings | subtypes, encrypted OMA-URI values, certificate navigation references |
| SettingsCatalog | Settings Catalog, endpoint security (new), compliance Settings Catalog, device preparation | paginated settings, full PUT on update, setting definition check in the target before any write (`Assert-IbrSettingDefinition`, command line and window) |
| AdminTemplates | Administrative templates | definition values and presentations, `updateDefinitionValues`; imported ADMX IDs are not remapped |
| EndpointSecurityIntents | Legacy intents and baselines | `createInstance` from template; the template is not checked before the creation, a missing one is refused by Intune |
| ReusableSetting | Reusable settings | an update keeps the inner id that Intune gave to the address group of the target |
| Roles | Intune roles | each role assignment read by its id: members and scope tags; a note in the plan for each role written |
| PolicySet | Policy sets | reference of each item by its kind, `update` action for the items and the assignments of an existing policy set |
| CompanyPortal | Company portal branding | second write after the creation for the four values that Intune replaces |
| Compliance | Compliance policies | scheduled actions at creation and update |
| Scripts | PowerShell, shell, remediations, custom attributes, compliance scripts | per-item content read, side files, run schedules in assignments |
| Autopilot | Autopilot deployment profiles | assignments created one by one |
| EnrollmentConfiguration | Enrollment Status Page, enrollment restrictions, other enrollment settings | default Enrollment Status Page updated only, default restrictions and settings never written, enrollment notifications and Windows Hello for Business blocked, scope tags of a co-management setting read in the list, priority, blocking app references |
| Apps | Mobile apps and relationships | apps with content and store-synced apps are never updated and restore their assignments only (`AssignOnly`); an app with content is created only with its saved package, app assignment settings: VPN profile id sent only when mapped, async publishing, relationships after all apps |
| AppProtection | App protection, managed app configuration | `targetApps` after creation |
| AppConfiguration | Managed device app configuration | targeted app IDs, platform payloads |

Contract tests run every adapter against fixtures: export then normalize gives a stable result; plan items are produced for each conflict mode; references found match the catalog.

## 6. References, mapping and dependency graph

### Reference kinds

Group, ScopeTag, AssignmentFilter, App, AppCategory, NotificationMessageTemplate, DeviceComplianceScript, CertificateProfile, GroupPolicyDefinition and SettingsTemplate (Microsoft objects with the same id in every tenant: never created, each one read in the target by the plan, which blocks the object when it is missing; the definitions of an imported ADMX have an id of their own in each tenant and are not remapped).

### Resolution rules

| Situation | Rule |
| --- | --- |
| Same tenant, referenced object still exists | match by object ID |
| Same tenant, referenced object deleted | treated as missing: restored if it is in the backup and selected, otherwise mapping required |
| Cross-tenant, object restored in this run | mapped to the new ID created in this run |
| Cross-tenant, object already in the target | match by match key (name plus type-specific properties). Groups: `displayName` first, then `mailNickname`, `securityEnabled`, `groupTypes`, dynamic rule if any |
| More than one candidate | **ambiguous**: manual choice required, the plan is blocked until resolved |
| No candidate | **missing**: manual choice (map to another object, or skip the reference). Skipping an assignment reference removes only that assignment and is recorded as a limitation |

The mapping is saved as a reusable file:

```json
{
  "mappingSchemaVersion": 1,
  "sourceTenantId": "...",
  "targetTenantId": "...",
  "entries": [
    { "kind": "Group", "sourceId": "...", "sourceName": "...", "status": "Mapped", "targetId": "...", "targetName": "...", "method": "NameAndProperties", "candidates": 1, "reason": "" }
  ]
}
```

`status` is `Mapped`, `PendingCreate` (the object is created by this run), `Missing`, `Ambiguous` or `Unconfirmed` (an earlier restore may have created the object: never created again until confirmed). `method` is `Id`, `Name`, `NameAndProperties`, `ObjectId`, `Journal`, `CreatedInRun`, `Manual` or `Global` (built-in objects with the same id in every tenant: scope tag `0`, settings templates, group policy definitions). `-Action Plan` writes the file; the operator sets `targetId` on the entries to choose and passes it back with `-MappingFile`. Each `Manual` entry is checked against the target at every run (the target object must exist); a stale entry becomes `Missing` with the reason. A file made for other tenants or with another schema version is refused.

References inside setting values. A value of type `deviceManagementConfigurationReferenceSettingValue` holds the id of a reusable setting: the SettingsCatalog adapter lists it as a reference at any depth, so the policy waits for the reusable setting in the graph and gets its new id. `Update-IbrSettingReference` completes these references in memory when a backup is opened, also for a backup made before 1.0.0; an id saved as plain text is a reference only when the backup holds a reusable setting with this id.

Object id match (method `ObjectId`). Same tenant only: the id in the backup is the id in the tenant, so an object (or a referenced object) that the list does not show is read by its own id; found and claimed by exactly one type of its kind, it is `Mapped`; HTTP 404: `Missing`; any other error or type: `Unconfirmed`.

Mapping file (method `Manual`). The object named by a mapping file is looked up in the list of the target, then, in any tenant, read by its own id with the same rules on every collection of its kind: found and of the expected type, it is `Mapped`; HTTP 404: `Missing`; any other error or type: `Unconfirmed`, and the plan blocks the object instead of creating a second one.

Backup reconciliation. `Invoke-IbrBackup -Registry` receives the objects known to exist: `Get-IbrRegistryExpectedObject` (restore journals of the tenant, Copy runs included, creations that succeeded and were not rolled back in the last 24 hours, plus the untrusted journals and unknown creations of that window as problems) and, in a live campaign, the objects of `created-objects.json` in state `Present`. For each object of a selected type that no list of the type shows (checked once all its collections were read): read by its id in the collection named by the journal, or in each collection of the type when it is not known (GET only), checked (same id, claimed by that type only, same name), then exported like a list item (full read, children, assignments, content files, SHA-256 in the manifest). The manifest `reconciliation` section lists each registry object with its status (`InCollection` provenance `Collection`, `Reconciled` provenance `Journal`, `Missing`, `ReadFailed`, `IdentityMismatch`, `ExportFailed`, `Contradictory`, `Excluded`) and the problems; a reconciled object is a warning (`CompletedWithWarnings`), any problem makes the backup `Incomplete`. An object in the list is never replaced by its read by id; an id is exported once; Graph answers are written as received. Outside the window the list is the reference.

Existence check. Intune lists can also show an object after its deletion (at least 20 seconds on the test tenant). `New-IbrRestorePlan` reads by its id each object of the target its items and their direct references were matched to (`Confirm-IbrMapEntry`, GET only, each object once). Not found by the collection that listed it and by the read the restore uses: it leaves the inventory and the entry is resolved again. Any other error proves nothing: the object stays existing and is never created again. Only the selected items are read, not the whole backup.

Journal match (method `Journal`). Intune lists can show a new object minutes after its creation (up to about 45 minutes for a compliance script on the test tenant), so an object that the list of the target does not show is also looked up in the restore journals of the run root for that target tenant (`Read-IbrJournalCreateEvidence`, read only; runs of another source tenant and `Copy` runs are ignored). Only a `CREATE` that succeeded (or a `RECONCILE_CREATE Created`) and was not deleted by a rollback that succeeded is a candidate; it is read again by its id (GET) and kept only if it is still of the type and has the same match key (name) as the backup object. One object confirmed: `Mapped` (`Journal`, the run named in `reason`); several: `Ambiguous`; deleted (HTTP 404) or renamed: ignored, noted in `reason`. A journal that is damaged before its last line, whose sequence numbers, run id, item keys or references are incoherent, or whose `plan.json` is missing or names another target tenant, is not trusted: the objects it created are `Unconfirmed`. A `CREATE Started` without outcome, or a `CREATE Failed` that does not prove nothing was created, is `Unconfirmed` too. A failed creation records `httpStatus` and `createResult`: `NotCreated` only when the request was refused before sending, or answered HTTP 4xx (not 408) on every attempt with no write of the creation answered before; otherwise `Unknown`. `Add-IbrCreateReconciliation` records, after a check made outside the tool, the outcome of such a creation (`RECONCILE_CREATE Created` with the target id, or `NotCreated`), appended to the journal; no entry is ever changed. The plan blocks `Unconfirmed` items (except in `Copy`). Resume (`-ResumeRunFolder`): a creation whose outcome is unknown is never sent again because the list does not show the object; the item fails with a reconciliation message, and a `RECONCILE_CREATE Created` makes the resume use the recorded id (`NotCreated`, or a failure recorded `NotCreated`, lets it create the object once). Limits: a backup reads the lists, so an object created minutes before can be missing from it; journals carry no signature or hash chain, so a changed target id is caught only by the identity read; on another computer, without the journals, only the list protects against a duplicate.
Names are matched without letter case and outer spaces, but only an identical name is used: when the single candidate differs so, the entry is `Ambiguous` (object, reference or group blocked) until the mapping file names the target; the resume of an interrupted creation never adopts it. Groups with the same name: the group with the same `mailNickname`, `securityEnabled`, `mailEnabled` and `groupTypes` is chosen (`NameAndProperties`); a single group with other properties is used with method `Name` and the differing properties in `reason`; otherwise the entry is `Ambiguous`.

### Dependency graph

- Nodes: selected backup items. Edges: references from `Get-IbrObjectReference`, plus implicit edges from the catalog layers (for example assignments after every object).
- Topological sort gives the execution order. A cycle stops planning and is shown with the objects involved; the only known legitimate cycle (app supersedence pairs) is handled by creating apps first and relationships in a later step.
- A reference to a type that is not selected and not found in the target is reported as **missing reference** before execution.

## 7. Backup format and versioning

```text
<BackupRoot>/<TenantId>/<yyyyMMdd-HHmmss>/          plain backup folder
<BackupRoot>/<TenantId>/<yyyyMMdd-HHmmss>.ibrenc    or: the same folder, zipped and encrypted (one file)
  manifest.json
  references.json            ID -> display name for groups, filters, scope tags, apps, templates
  secrets.json               only in an encrypted backup made with Include secrets
  packages.json              only with Include packages: state of the package of each app
  <TypeKey>/<SafeName>__<Id>.json
  <TypeKey>/<SafeName>__<Id>.assignments.json
  <TypeKey>/<SafeName>__<Id>.<ps1|sh|png|admx|adml>
```

`manifest.json`:

```json
{
  "backupSchemaVersion": 3,
  "toolName": "Smart Intune Backup & Recovery",
  "toolVersion": "1.1.0",
  "catalogVersion": "0.2.0",
  "createdUtc": "2026-12-18T10:00:00Z",
  "tenantId": "...",
  "tenantDisplayName": "...",
  "intuneServiceRelease": "2611",
  "intuneServiceReleaseSource": "Manual",
  "intuneServiceReleaseDetectedAtUtc": "2026-12-20T09:00:00Z",
  "intuneServiceReleaseStatus": "Available",
  "account": "delegated user or application id",
  "types": [
    { "key": "CompliancePolicy", "api": "beta", "count": 12, "supportTargetAtBackup": "Full", "supportValidatedAtBackup": "Partial", "errors": 0 }
  ],
  "files": [ { "path": "CompliancePolicy/...json", "sha256": "..." } ],
  "secretsIncluded": false,
  "secretValues": 0,
  "encryption": { "cipher": "AES-256-GCM", "protection": "Password" }
}
```

- **Integrity**: every file hash is checked when a backup is opened; a mismatch blocks restore of the affected items. A file that is not in the manifest makes the backup not valid and is never read; the other objects stay usable. The findings are shown in the window and in the log.
- **Unreadable object**: a right hash says that a file did not change, not that it can be used. When a backup is opened, each object file must hold the expected shape: metadata (type key, source id, references, flags, missing secrets, assignments file name), object with its id, match key and collections, and a list of assignments that each have a target. An object that fails is listed with its problem, logged and Blocked in the plan; its content is not used when its shape is wrong. The other objects stay usable. An unreadable `references.json` or `secrets.json` is reported with the integrity check.
- **Limit of the integrity check**: the manifest is not signed. It finds damaged, missing or added files, not a deliberate change of a file and of the manifest together. An encrypted archive is authenticated with its password or certificate. Restore only backups you trust.
- **Intune service release** (schema 3): the release shown on the Tenant status page of the Intune admin center (for example `2611`). No documented Graph API (v1.0 or beta) returns it, so it is entered by hand: `-IntuneServiceRelease`, the tenant profile (`IntuneServiceRelease`, `IntuneServiceReleaseCheckedUtc`) or the GUI field; otherwise `Unknown` (release and date `null`, source `Unknown`). Source `Graph` is kept for a documented API later; undocumented admin center endpoints are never used. The integrity check refuses inconsistent values. A restore compares the backup release with the target release (`Same`, `Different`, `Unknown`) in the plan and both reports; `Different` is a warning, never a block. Schema 2 backups are read as `Unknown`.
- **Versioning**: `backupSchemaVersion` is the format of the folder; `catalogVersion` is the type definitions used. `Update-IbrBackupSchema` reads older backups step by step (schema N to N+1, in memory only: the files and their hashes are never changed) and records `migratedFrom`. Schema 2 (tool 0.3.0) added `secretsIncluded`, `secretValues` and `encryption` to the manifest and `secretsIncluded` to each object; a schema 1 backup is read with the values it implies (no secret, no encryption). A backup newer than the tool is refused with a clear message.
- **API drift**: each type records the API version used. When restoring an old backup, the setting definitions are read in the target before any write and the restore stops when one is unknown or does not match. The plan reads each Microsoft template and ADMX definition by its id (`Get-IbrGlobalReferenceCheck`, once per id and per plan): absent (HTTP 404, or HTTP 400 with the code `ResourceNotFound`) or not readable, the object is blocked; superseded, a note. A policy with many ADMX definitions therefore adds one GET per definition to the plan. For an expedited quality update, the plan reads the Microsoft update catalog once (`Get-IbrExpeditedReleaseCheck`): a release no longer offered, or a catalog that cannot be read, blocks the object. The same reading serves the version of a feature update profile (`Get-IbrFeatureVersionCheck`); a profile of the target that already uses this version is not blocked.
- **Known limitations**: a `contentFiles` entry marked `required` (imported ADMX: `content`, `groupPolicyUploadedLanguageFiles[].content`) that Graph does not return is recorded in the item metadata (`limitations`, flag `ContentNotReturned`) with the catalog `missingLimitation` text, not as a warning. The type result counts `limitedItems`; such a backup is never `Complete` (at best `CompletedWithWarnings`); Verify lists the limitation; the window shows it after the backup, in the source summary and in the object detail; the restore plan blocks the object ("Known limitation ... cannot be restored automatically") whatever its type.
- **Secrets**: by default secrets are never exported; values Graph hides are recorded as missing secrets in the item metadata (`secretsNotExported`). See "Include secrets" below.

### Encrypted archives

`SmartM365.IntuneBackupRecovery.Protection.psm1`, .NET built-in cryptography only.

```text
"IBRENC01" | header length (uint32) | header (JSON) | chunk 0 | chunk 1 | ...
chunk = plaintext length (uint32) | ciphertext | GCM tag (16 bytes)
```

- The backup is written as a folder, zipped, encrypted in 1 MiB chunks with **AES-256-GCM** into `<stamp>.ibrenc`, read back and authenticated; only then is the plaintext folder overwritten with zeros and removed. The plaintext folder and the zip are in the temporary folder of the user (`SmartM365-IBR-Backup-*`), never in `BackupRoot`, which can be synchronized: there, an empty `<stamp>.partial` folder marks the backup as running. When the program is killed, the viewer shows the folder that is left and can remove it, and the backup retention removes it after one day.
- **Password**: key material from **PBKDF2-HMAC-SHA256, 600,000 iterations**, a **random 32-byte salt** per archive, at least 12 characters. The password is never written anywhere (archive, configuration, logs); the GUI and the CLI read it as a `SecureString`.
- **Certificate**: random key material wrapped with **RSA-OAEP-SHA256** by the certificate public key; the private key is needed to open the archive. This is the mode of scheduled backups: no password to store.
- **Nonce**: 8 random bytes per archive followed by the chunk counter, so a nonce is never reused under a key (the key is unique to the archive anyway).
- **Authentication before extraction**: each chunk is authenticated with associated data made of the header hash, the chunk counter and a final-chunk flag. A changed header, a changed, removed, reordered or truncated chunk and bytes appended after the last chunk all fail. Every chunk is authenticated before the zip is opened; nothing is extracted from an archive that fails, and zip entries outside the destination are refused.
- A key check value (SHA-256 of the second half of the key material) tells a wrong password or certificate (`WrongKey`) from a damaged archive (`Corrupted`). Errors carry exit code 4.
- The header keeps a few readable values (tenant id and name, date, status, counts) so lists and retention work without the key; they are authenticated when the archive is opened.
- Opening or checking an archive (`Open-IbrArchiveContent`) decrypts it in one memory buffer, overwritten at the end: no plaintext file is written, and the zip is read only after every chunk is authenticated. An archive larger than 512 MB is extracted to a temporary folder, read, then overwritten and removed.
- **Speed**: the files of a backup are listed once, and each file is read once: what is loaded is what was hashed. From 400 files, up to four threads read, hash and parse them; the checks and the result are the same as with one thread, and a file that a thread did not return is read again by the main one.

### Package library (Include packages)

Off by default (`-IncludePackages`, or **Save the packages of the apps** on the Backup tab). The backup, the creation, the resume after a cut upload and the rollback were tested on a real test tenant with fictitious files (2026-12-27).

- Microsoft Graph returns the content of a Win32 app **encrypted**, without its key. The key is only in the `.intunewin` file that was published, so the user gives a folder with these files (`-PackageSource` or `Backup.PackageSource`).
- **MSI and MSIX line-of-business apps** (`windowsMobileMSI`, `windowsUniversalAppX`): the original `.msi`, `.msix`, `.appx` or bundle is kept, found in the same folder. Intune encrypted it with a key that nobody can read again, so its content cannot be compared. The file is recognized by its exact size and by the identity written in it: product code, version and upgrade code (when Intune returns it) for an MSI; name, publisher, version, architecture and bundle or not for an MSIX. `packages.json` says it (`match`: `Identity`, or `Content` for a Win32 app). A file signed again with the same version and the same size would match too. An MSI or MSIX file changed after its signature is refused, and the message names the signer. When two different files match, none is kept and the backup says why. The files are read, never run. An MSIX app with dependency packages is `NotSupported`.
- **macOS, iOS and Android line-of-business apps** (`macOSPkgApp`, `macOSLobApp`, `macOSDmgApp`, `iosLobApp`, `androidLobApp`): same principle with the original `.pkg`, `.dmg`, `.ipa` or `.apk`. An IPA is recognized by its bundle id, version and build; an APK by its package name, version code and version name; a PKG by the ids and versions of its `Distribution` or `PackageInfo`: the main app must be there with its version. A DMG cannot be read without mounting it, and a PKG does not always name the main app: only the file name and the exact size are compared then (`match`: `Name`), and the backup, the log and the plan ask to check the file. A PKG that gives another version for one of the apps (`bundle`) is refused; the version of the installer (`pkg-ref`, `pkg-info`, `product`) can prove the app but never refuses the file, because it is often 0 or a number of its own. Different files that match are never chosen between, even when only one names the app. **Signature** (`signature` in `packages.json`): Windows checks the one of an MSI or MSIX (`Trusted`, `NotTrusted`, `None`), and the signer is given as a fact only when it is trusted; the one of the other files is `NotChecked`. The backup and the plan say it. Apple VPP, managed Google Play and the apps of the Enterprise App Catalog have no file to keep.
- **Proof**: the encrypted content starts with its HMAC-SHA256 (32 bytes) and its initialization vector (16 bytes). `Packages.psm1` reads these 48 bytes from the Azure storage address that Graph gives and compares them with the ones of each file. A file name is never a proof. Only GET requests; https and the Azure storage servers only, no redirection, the sign-in token is never sent there, and the address is never logged.
- **Check before a copy**: HMAC of the whole content, decryption with the key of the package, size and SHA-256 of the result, and a zip file inside. A damaged file is refused.
- When the package folder holds a file that matches, it decides: the library can keep an older file with the same version and size. The backup then says that the library holds another matching file. A file recognized less well (name only), without the trusted signature of the library file or signed by another publisher is refused: nothing is chosen. Two different matching files in the package folder, or in the library when the folder has none, are never chosen between.
- **Library**: `<PackageStore>/<TenantId>/<package id>.ibrpkg` (`Paths.PackageStore`), one encrypted file per package, same format as a backup archive. A package is saved once: a stored file is reused only after it was read completely (every chunk authenticated, SHA-256, package id, content). Its readable header is never trusted alone. When the password or the certificate of the backup does not open the stored file, the package is saved again under another name. A `.intunewin` file holds its own key, so the packages need an encrypted backup.
- `packages.json` gives one status per app: `Saved`, `Missing`, `Outdated` (only an older package is in the library), `Damaged`, `NotSaved`, `NotChecked`, `NoContent`, `NotSupported` (a type of app whose file cannot be kept). A package that is not saved makes the backup `CompletedWithWarnings`, never `Incomplete`: the configuration of the app is saved. Without Include packages the backup is the same as before; the backup schema does not change.
- `-Action VerifyPackages -BackupPath <backup>` makes the same complete check of every package that the backup says it saved.
- Nothing is ever removed from the library, and the backup retention does not touch it.
- **Windows**: the Backup tab asks for the folder of the package files and shows the library; the result, the Backups tab (column Package) and the backup viewer (sheet of the app, Backup health) say which packages are saved. **Verify integrity** also reads the saved packages completely. The status bar shows how much of a package is sent. The viewer never reads the library.

**Restore** (`-Action Plan` or `Restore` with `-IncludePackages`, or **Create missing apps with their saved package** on the Restore tab):

- `Enable-IbrPackageRestore` opens the creation object by object, in memory: an app of these types whose package is `Saved` in `packages.json`. The catalog does not change and still refuses the creation of an app with content; without the option the restore is the same as before.
- **Dry run**: the package is read and checked completely. The app is `Blocked` when its package is missing, damaged or different (SHA-256 of the backup), when the password does not open it, or when the app uses an install script kept in Intune (not in the backup). The preview gives the size to send and every write.
- **An existing app is never changed**: only its assignments are applied, as before.
- **Level**: `Partial` since 1.1.0 (`$script:IbrPackageCreateLevel`), so also on a Production profile, with every confirmation of a restore. No installation on a device was tested.
- **Order**: check of the package again (nothing is created when it fails), creation, content version, upload in blocks of 8 MiB, commit with the key of the package, publication, read of the first 48 bytes that Intune delivers, then categories, assignments and relationships. The journal has a `CONTENT` operation.
- **Original files**: the file is encrypted in memory while it is sent, with a new key each time, as the Intune portal does. The key goes only to Intune, in the commit. The first 48 bytes of what is sent (HMAC and initialization vector, not secret) are written to the sealed journal before the upload: on resume, a content that Intune already holds is used only when it starts with them. A name and a size are never enough.
- **MSI and the install context**: Intune accepts `useDeviceContext`, even `false`, only for a dual-mode MSI (`MsiExecutionContext="Any"`). For any other MSI it is neither sent nor expected.
- **Manifest of a macOS file**: Intune writes it itself and refuses any manifest sent with a `macOSPkgApp`, `macOSLobApp` or `macOSDmgApp` file. The backup keeps the one Intune returned, but it is never sent.
- **macOS app not installed as managed**: Intune refuses `uninstallOnDeviceRemoval`, even `false`, in the assignment settings of a `macOSLobApp` without `installAsManaged`. A `false` or empty value is then not sent; `true` is sent as it is, so that nothing is dropped silently.
- **System versions**: Intune returns every system version it knows in `minimumSupportedOperatingSystem`. A version added since the backup and equal to `false` is not a difference; any other change is.
- The package is never written in clear text: `Open-IbrProtectedFile` decrypts it in memory, one chunk at a time.
- The upload goes only to the Azure storage servers, without the sign-in token and without redirection. A refused address (HTTP 403) is renewed; a busy answer or a network cut sends the block again. No key and no address in the log, the journal, the plan or the report.
- **Resume**: a content that Intune already holds completely is used; otherwise the package is sent again from its start, in the content version left open by the interruption (Intune refuses a second one until the first is committed), with a new upload address when the old one is no longer valid. An app that delivers another content is never changed. The Runs tab resumes such a run too.
- **Rollback**: removes the relationships that the run wrote on the app it created (`relationshipKeys` in the journal), then deletes the app, and its content with it. An app that holds any other relationship, added later for example, is kept with its assignments, and nothing is sent. Intune refuses to delete an app linked to another one (HTTP 400), in either direction: an app that another app uses stays, with the reason.
- **Linked apps**: Intune shows a relationship on both apps. Only the app that depends on the other writes it; the other side (`targetType` `parent`) gives no order to the plan.

### Include secrets

- Off by default; refused unless the backup is encrypted (CLI, GUI and engine check it).
- Exports only what Graph really returns: today the encrypted OMA-URI values of custom device configurations, read with `getOmaSettingPlainTextValue`. Wi-Fi and VPN keys, certificate passwords, Settings Catalog secret settings and app secrets are never returned by Graph and stay listed as missing secrets. Graph returns the OMA-URI values only to a sign-in that holds `DeviceManagementConfiguration.ReadWrite.All`. When Graph refuses a value, the object keeps it as missing and gets a warning.
- Values go to `secrets.json` inside the archive only; object files list the paths included (`secretsIncluded`) but never the values. Secret values are never shown in the GUI explorer, written to logs, journals, comparison or restore reports.
- On restore, an included value is sent in clear text over TLS (Intune encrypts it again; `isEncrypted` and `secretReferenceValueId` are read-only and removed). Intune does not return it, so the object is validated as Partial with a limitation that says so. A value that the backup holds in clear and that Intune encrypted when it was restored gets the same result (`Get-IbrSecretComparison`): the target must say it is encrypted and return only a mask; any other difference stays Failed.

## 8. Restore pipeline

```text
1. Load backup         integrity, schema migration in memory, catalog check
2. Select              domains, types, objects; global mode; per-object overrides
3. Connect target      permission preflight for the selected types (write scopes)
4. Map                 references and groups; ambiguous and missing items resolved
5. Plan (dry-run)      action per object, order, reversibility, blocked items, known limitations
6. Review              plan shown and exportable (CSV/HTML); nothing written yet
7. Confirm             operator types or selects the target tenant name shown from Graph
8. Snapshot            pre-change export of every target object that will be updated or re-assigned
9. Execute             in dependency order, each operation journaled before and after
10. Validate           read back and compare every restored object with the backup
11. Report             results, Verified / Partial / Failed, manual actions, journal path
```

### Restore modes

| Mode | Behaviour |
| --- | --- |
| Missing only | Create objects absent from the target; never touch existing objects. Default mode. |
| Missing + update | Create missing objects; update existing matched objects (same tenant or explicit cross-tenant choice). |
| Copy with suffix | Always create new objects with a configurable suffix, even when a match exists. |
| Assignments only | Create no object; apply saved assignments to matched existing objects (after mapping). Existing assignments are replaced only when the operator chooses "replace"; "merge" is the default. |

Plan actions: `Create`, `Update`, `Assign`, `Skip`, `Blocked`, each with its reasons and the item limitations. Copy mode creates objects without their assignments. The target object is checked too, in the plan and again just before the write: a built-in object of the target is never changed, and a default object is changed only from the default object of the backup, even when an ordinary object of the backup has its name. Default objects (Default ESP, Default scope tag) are never created: Skip in Copy mode, Update only otherwise. Built-in objects are skipped. An object is `Blocked` when its backup file fails the integrity check, when the type is export only, when a target match is ambiguous (except in Copy mode), when a reference cannot be resolved, or when the type is not validated (below). An unresolved group in an assignment blocks the object; `-SkipUnresolvedAssignments` drops only that assignment and records it. Objects are ordered by reference and catalog layer; a cycle blocks the objects involved.

### Validation mode and production guard

- Types whose `supportValidated` is `None` or `ExportOnly` are never written, except in **validation mode** (`-AllowUnvalidatedTypes`), which is refused unless the tenant profile has `Environment = Test`. The live validation tools use it on a test tenant.
- A profile with an app registration can also sign in interactively (`-InteractiveSignIn`, **Interactive sign-in** in the window). `ConvertTo-IbrInteractiveProfile` works on a copy: delegated sign-in, no application id, no certificate, no `AllowCertificateWrite`. The tenant, the environment, the usage and the encryption rules do not change, so a BackupOnly profile stays read only and a Production restore asks the same confirmations.
- Restore and rollback need a delegated sign-in (an administrator) and `-ConfirmTenant <tenantId>`, checked against the connected tenant before any write. A profile with `Environment = Production` (the default) also needs `-ConfirmProductionTenant <tenantId>`. Write permissions missing from the sign-in stop the run before any write.
- Plan (`-Action Plan`) only reads the target.

## 9. Transaction journal

Every restore run has its own folder `<RunRoot>/<TenantId>/<yyyyMMdd-HHmmss>-<6 hex>/` with `plan.json`, `journal.jsonl`, `snapshot/`, `mapping.json`, `report.json` and `report.html`. The journal (JSON Lines) is created empty when the run starts:

```json
{"seq":12,"timeUtc":"2026-12-18T10:02:11.123Z","runId":"...","itemKey":"DeviceConfiguration|...","typeKey":"DeviceConfiguration","sourceId":"...","displayName":"...","endpoint":"/deviceManagement/deviceConfigurations","operation":"UPDATE","status":"Started","targetId":"...","reversibility":"Reversible","snapshotFile":"snapshot/...json"}
{"seq":13,"timeUtc":"2026-12-18T10:02:11.456Z","runId":"...","itemKey":"DeviceConfiguration|...","operation":"UPDATE","status":"Succeeded","targetId":"...","refSeq":12}
```

- `operation`: `CREATE`, `UPDATE`, `ASSIGN`, `RELATIONSHIP`; for rollback `ROLLBACK_CREATE`, `ROLLBACK_UPDATE`, `ROLLBACK_ASSIGN`, and their verification `VERIFY_ROLLBACK_CREATE`, `VERIFY_ROLLBACK_UPDATE`, `VERIFY_ROLLBACK_ASSIGN` (status `Verified` or `Failed`, `refSeq` = the rollback operation; a reconciliation entry adds `reconciles` = the failed verification it settles).
- A record is written with `status = Started` before the Graph call; the outcome (`Succeeded` or `Failed` with the error message) points back to it with `refSeq`.
- Only the fields above are written: no object value, secret, token or request body. Snapshots (the target object and assignments before an update or an assignment change) are written in `snapshot/`. An update with no difference from the target is not written (no journal record).
- `reversibility`:

| Value | Meaning | Example |
| --- | --- | --- |
| Reversible | The tool writes the snapshot back | update of a policy; assignment change |
| ReversibleWithConfirmation | Undo means deleting an object created by this run, confirmed object by object | created policy |
| ManualOnly | The tool lists the operation but does not undo it | app relationships (supersedence, dependencies) |
| NotReversible | No previous state exists or Graph cannot write it back | reserved; no operation uses it yet |

### Resume after interruption

`-Action Restore -ResumeRunFolder <run folder>` reloads the saved plan and mapping and appends to the same journal. Succeeded operations are skipped (`CREATE (done before resume)`); the ids of objects created before are reused. A `CREATE` left in `Started` is adopted when exactly one target object has the same match key (`CREATE (found on resume)`); it is sent again only when the journal proves that nothing was created, otherwise its outcome is unknown and it is not created again. Objects whose dependency failed are `Skipped`.

A resume passes the checks of a first restore, in the command line and in the window (`Get-IbrResumePreview`): the saved plan is checked again (target and source tenant, backup date, `Environment` of the profile, validation mode, allowed actions, validated level, each object in the backup), the changes left are previewed (GET only), every setting definition still to write is read in the target, and the write policy accepts only the writes of that preview. The window needs **Preview resume** first, then the typed target tenant id and, for a Production profile, the production confirmation; it stops when the preview made again just before the writes is different.

### Allowed Graph addresses

The address of a request can come from a backup, a journal or a Graph answer (next page). Before each request, reads included, `Assert-IbrGraphUri` refuses anything other than `https://graph.microsoft.com/beta` or `/v1.0`, a path that goes up, and an address that is not in the catalog (`Get-IbrGraphDestination`: endpoints of the types, plus the lists that are only read; the endpoints of a type without a restore block can be read, never written). Nothing is sent, so the sign-in token never goes to another server. The endpoint of a backup object or of a journal entry must also be an endpoint of its own type.

### Rollback

`-Action Rollback -RunFolder <run folder>` (and a GUI screen) reads the journal from the newest operation to the oldest:

- `CREATE`: delete the created object, confirmed object by object (ConfirmImpact High; `-Force` in the CLI). An object already gone before the delete (HTTP 404, or HTTP 400 `ResourceNotFound` on the read of that id) is counted as rolled back. Updates and assignments of an object created by the run are `NotNeeded` when this rollback deletes the object (or a previous one did), selected or not; without that deletion they are put back from their snapshots like any other.
- `UPDATE` / `ASSIGN`: write back the snapshot through the adapter.
- Checks of each operation, in the dry run and again in the rollback. The seal of the run is checked first (see [Seal of the runs](#seal-of-the-runs)). Runs without a seal stay possible, so the journal, the plan and the state files are still not trusted alone:
  - Run (`Assert-IbrRollbackOperation`): the run id of the entries is the name of the run folder, each sequence number is used once, `targetId` is an object id, and `plan.json` holds the object once with the same type, source id and name. For a `CREATE`, the plan action is `Create`, the plan did not know the target id, and the journal holds one creation with its start. For any other operation on an object that existed before the run, the target is the one of the plan.
  - State file (`Read-IbrRollbackSnapshot`): only `snapshot/<file>.json` of the run folder, named after the operation; absolute paths, `..`, sub-folders and links are refused; its type, target id, Graph path and object id must be those of the operation.
  - Object to delete (`Assert-IbrCreatedObject`): read before the confirmation, which shows its real name, and again just before the DELETE. Its id, exact name (with the suffix of a copy) and type must be those of the plan; when Graph returns `createdDateTime`, it must fall within the creation recorded by the journal, 15 minutes of clock difference allowed. A difference keeps the object: check it and delete it by hand. In the CLI one refused operation stops the whole rollback before any write.
  - Limit: when a run has no seal, somebody who can change the plan, the journal and the state files together can make them agree. Protect the run folder like the backups.
- `RELATIONSHIP` and other `ManualOnly` operations: listed, never attempted.
- Selection (`-Seq`, GUI ticks): `Get-IbrRollbackSelectionModel` lists the operations with their dependencies (a change undone by deleting its object; an older `UPDATE` or `ASSIGN` that needs the newer ones of the same kind on the same object first) and `Test-IbrRollbackSelection` refuses an empty selection, an operation that cannot be rolled back, and an older change without the newer ones. The engine and its dry run apply the same check before any request. Operations left out are reported `NotSelected`.
- GUI: the Rollback screen shows the dependencies, locks the changes undone by a ticked deletion, and enables "Roll back selected" only after a dry run of the selection as it is now; the rollback then runs under a write policy limited to the writes of that dry run. The operator types the target tenant id and, on a Production profile, ticks the production confirmation. The dry run is made and shown again before the last question, which lists the real names, and once more just before the first write: when its fingerprint (`Get-IbrRollbackFingerprint`: operations, writes, content of the objects, assignments and state files) is another one, nothing is written and the new dry run has to be confirmed. The screen shows each result (`RolledBack`, `NotNeeded`, `NotSelected`, `Failed`...) and its verification.
- Operations already rolled back are reported `AlreadyRolledBack`, so a rollback can be run again safely. This status is read from the journal only: in a dry run it is not a proof that the object is gone.
- After each rollback operation the target is read again (`-VerifyAttempts`, `-VerifyDelaySeconds`). The verification is journaled apart (`VERIFY_ROLLBACK_*`): a failed or unreadable verification never turns a succeeded delete into a failed one. `Get-IbrRollbackVerificationState` gives the state per operation; `Add-IbrRollbackReconciliation` appends a `Verified` entry after a read-only check confirms the rollback (append only).
- Status words: `RolledBack` is the status of the engine result for one operation; the journal keeps `ROLLBACK_*` (`Succeeded` or `Failed`) and `VERIFY_ROLLBACK_*` (`Verified` or `Failed`). The state of the tenant always prevails: check it with a new read (for example `Tools\LiveValidation\SmartM365-IntuneBackupRecovery-LiveVerify.ps1`).

Rollback is itself journaled. It is never started automatically after a failure.

### Seal of the runs

`plan.json` and `journal.jsonl` say what a resume writes and what a rollback deletes. `Seal.psm1` shows whether they changed after the tool wrote them.

- Each journal line ends with a `seal`: HMAC-SHA256 of the line, of the run id and of the seal of the line before. A line that is changed, added, moved or removed breaks the chain.
- `seal.json` holds the SHA-256 of `plan.json`, `mapping.json`, `report.json` and each state file, the number of journal lines and the last line seal, with its own HMAC. `report.html` is not sealed.
- The key is random (32 bytes), made at the first sealed run, protected by Windows for the current account (DPAPI) in `%LOCALAPPDATA%\SmartM365\IntuneBackupRecovery\run-seal.key`. A key that Windows cannot open is kept aside, never overwritten. No object value is in the seal.
- The journal is written first, then `seal.json`. After an interruption the journal can be ahead of `seal.json`, or end with a cut line: neither is a change. A file written during the interruption gives `Unsealed`.

| State | Meaning | Resume and rollback |
| --- | --- | --- |
| Valid | Nothing changed since the tool wrote it | Allowed, with every other check |
| Altered | Plan, journal, mapping, report or state file changed, or the seal of a run sealed here removed or replaced | Refused before a request, dry run included; no switch allows it. The run is not used either to match the objects of a next restore |
| Unsealed | Run of an earlier version, or continued without its key | Command line: `-AcceptUnsealedRun`. Window: said under the run and in the last question |
| OtherKey | Made by another Windows account or on another computer | As Unsealed. Continuing it there ends its seal: its owner can still check what was sealed before; what was added then is not proved, and is used only after the same acceptance |

The engine itself refuses to write to an Unsealed or OtherKey run until the entry point records the acceptance (`Approve-IbrUnsealedRun`), so a tool cannot skip it. The runs sealed by an account are listed next to its key (`run-seal.key.runs`, an HMAC of each run id).

An older run is never sealed afterwards: that would approve what it holds. The entry points turn the seal on (`Initialize-IbrRunSeal`); the engine then checks it in the resume and rollback previews and again before the first write. When Windows refuses to make the key, the restore goes on without a seal and logs a warning.

Limits: a program running as the same Windows user can use the same key; on another computer or account, or when the run folder and the ids inside it are renamed, removing every trace of the seal gives an unsealed run, not an altered one, which is why it has to be accepted; a complete older copy of a run folder is still valid.

### Portable restore register

The journals of a computer say what its restores created. `Register.psm1` carries this to another computer or Windows account, so that a restore made there does not create the same objects again.

- Export: one `.ibrreg` file for one target tenant, from the runs of the run root (Copy runs included) and the registers already imported. For each creation: type, source id, target id, name, date, outcome, rollback state. No setting value, no assignment, no secret. A run that is damaged or altered is exported as not trusted.
- The file is an archive of `Protection.psm1`, always with a password: AES-256-GCM authenticates it, so it cannot be changed without the password. A certificate is refused, because its public key is enough to write a false file. The Windows seal key is not used in the file: it would not open on another computer.
- Import, without a connection: password and authentication, tenant id, schema, then every field is checked (type and Graph address of the catalog, ids, dates, states) and rebuilt; anything else is dropped. The result is kept in `<run root>/<tenant>/registers`, sealed for the Windows account. The one imported by another account is left out with a warning; one that changed after its import stops the plan and makes the next backup Incomplete, until its file is deleted and the register imported again.
- Use: `Read-IbrJournalCreateEvidence` reads the runs of the journals and of the imported registers. For a run known twice, the latest state is used; a local run that is not trusted stays so. The rules of the journal match do not change: the object is read again by its id and must have the same type and match key, and a creation without outcome is never sent again.
- Limits: it is a picture at the time of the export, not a synchronization. It helps when the list of Intune does not show an object yet, or when the outcome of a creation is unknown; an object renamed since is not matched. It cannot resume nor roll back a run, which needs the run folder.

## 10. Post-restore validation

After execution, every restored object is read back with `Get-IbrTargetObjectState` and compared with the mapped backup object (`Compare-IbrObject`): arrays are compared as sets, null, empty and missing values are equal, and the following are ignored: properties the service adds at the top level, nested `createdDateTime` / `lastModifiedDateTime`, child ids and the catalog `compareIgnore` and write-removed paths. Assignments are compared by target type, group, filter and intent. Differences list only paths, never values.

Intune can show the assignments of an object some time after the assign action. When assignments were written and the only differences are assignments (missing, or not expected in Replace mode), the validation reads the target again, GET only, and stops as soon as everything matches. Default waits: 5, 10, 15, 30 and 60 seconds (6 reads). A type may declare its own waits in the catalog, `restore.assignmentReads` (`delaysSeconds`, 1 to 20 waits of 0 to 300 s, 600 s in all at most, and a `reason`); no type declares them today. `Invoke-IbrRestorePlan -AssignmentVerifyDelaySeconds` replaces the waits of every type (tests, diagnostics). The verification of an assignment rollback of a type with catalog waits uses them instead of `-VerifyAttempts` / `-VerifyDelaySeconds`; the rollback write is never repeated. Each read, its duration and the outcome are logged and the validation records `readAttempts`. A property difference fails at once, nothing is written again, and assignments that still differ after the last read keep the item Failed.

Type isolation (live write campaigns). A campaign document with `isolateTypeFailures` (set by the global write campaign) does not stop at the first step of a type that fails on its own result (a Restore or Rollback step Failed or Stopped: Graph refusal, validation difference, dry run not as expected). The later steps of that type and of the types whose `dependsOn` names it are not run (status `Isolated`); when objects may be left in the tenant, the Rollback and Verify steps of the types they depend on and of the `sharedTypes` (scope tags and filters, which the left objects may still reference) are not run either; every other type goes on and the read-only Final steps still run. The campaign ends Failed and lists each isolation (`isolatedTypes`) with the blocked and kept types. A failure of a shared type blocks every type. A safety problem still stops the whole campaign: session expired, a write whose result is unknown (no result, transport error, HTTP 408 or 5xx: the object may exist, so no new creation until it is reconciled), a write outside the allow list or refused by the campaign filter, the write policy or the guard, more writes than allowed, a write in a step without writes, a prerequisite missing or changed, a step that raised before running. No write is ever repeated and nothing is rolled back automatically: the left objects go to the manual rollback plan. A campaign with isolated steps is never resumed.

| Status | Rule |
| --- | --- |
| **Verified** | No difference outside generated properties; assignments match the mapped assignments |
| **Partial** | Differences only on documented limitations (secrets not exported, content not uploaded, references skipped by the operator, properties Graph ignores on write listed in the catalog) |
| **Failed** | Graph error, object missing after creation, or any undocumented difference |

Each Partial and Failed result lists the property paths that differ. Undocumented differences found during tests are the main input to raise or lower a type's validated level, or to add a documented limitation to the catalog and the matrix.

The same comparison engine is used by **Compare** (backup to tenant, backup to backup).

### Windows

Three WPF scripts, each in its own process: the home window starts the two others and loads neither the engine nor Microsoft Graph. They share one theme file and one masking file, both without any Graph, engine or file access.

**Backup and restore.** The window has four tabs: **Backup** (type selection with target and validated levels, backup folder), **Backups** (backup list, integrity check, object explorer with search, type filter and JSON detail), **Restore** (mode, assignment mode, copy suffix, mapping file, validation mode on Test tenants only, plan, mapping and result grids) and **Runs** (run list, report, resume after its preview, selective rollback). Sign-in, backup, plan, restore and rollback run in one background runspace that keeps the Graph session; the log panel shows the engine log.

Before a restore the operator types the target tenant id; a Production profile also needs a ticked production confirmation; a last dialog shows the counts of the plan. Write permissions are requested only when "Write permissions" is ticked at sign-in, or when a restore needs them (the window offers to sign in again).

`-Demo` replaces the tenant profiles with two simulated tenants (Demo-Contoso from the anonymized fixture, Demo-Fabrikam empty with groups of the same names); backups and runs go to a temporary folder deleted when the window closes. `-SmokeTest -Demo` runs the whole scenario (back up Contoso, open and explore the backup, plan and restore to Fabrikam in validation mode, roll everything back) through the same functions as the buttons and exits 0 only when no error was logged. It is run before every GUI change, with `-ValidateOnly` covered by the test suite.

**Backup viewer.** The viewer loads the engine modules but installs a transport that refuses every Graph request, and calls only the backup list, the integrity check, the archive reading and the source loading. All of it runs in a background runspace:

1. the engine opens the backup (integrity, decryption in memory);
2. the objects are copied without their secret values: paths listed by the backup or the catalog, Settings Catalog secrets, encrypted OMA-URI values, and property names that denote a secret. Scripts, OMA-URI and app configuration values are kept but shown only with "Show content";
3. the menu, the references between objects and the health lines are computed once.

The window then works in memory only. The type to menu table (`Viewer.Menu.ps1`) must cover the 41 types of the catalog; a test checks it. Folders left by an interrupted opening are only reported; they are removed after a confirmation, and only when they are older than 24 hours.

**Comparison of two backups.** `Viewer.Compare.ps1` opens the two backups in the background runspace, lets the engine (`Compare.psm1`) pair the objects and decide which ones differ, then compares the masked objects property by property for the display. Elements of a list are paired by name or id, not by position. Hidden contents are compared through a fingerprint made with a random key that is lost when the comparison is closed; no fingerprint and no secret reaches the window. When the engine finds a difference that the masked objects do not show, the page says so. `Viewer.CompareWindow.ps1` is the page; its report is the one of the command line (names and property paths, no value), in a new folder and never inside a backup.

**Terms of use.** `Terms.ps1` holds the version, which must be the one of `TERMS-OF-USE.md` (tested). The gate is in the entry points, not in the engine: at the first start of the backup and restore window for each Windows user and version (`%LOCALAPPDATA%`, version and date only), in the confirmation of each restore, resume and rollback, and `-AcceptTermsOfUse` for `Restore` and `Rollback` on the command line (not for `-DryRun`). It is always in addition to the tenant id and Production confirmations. The demonstration and `-ValidateOnly` do not ask it at the start.

### Scheduled backups and certificate sign-in

- A tenant profile with `AuthMode=Certificate` signs in as the application. Before sign-in the certificate is checked (present in `CurrentUser\My` or `LocalMachine\My`, private key available, inside its validity period); a warning is logged when it expires within `CertificateExpiryWarningDays` (30 by default).
- The session is **read only and locked** until the sign-out: after a certificate sign-in, or on a BackupOnly profile, the request layer refuses every method but GET, whatever the app registration allows, and `Set-IbrGraphSessionMode` cannot open the session. The CLI and GUI refuse Restore and Rollback for every certificate profile. The sign-in message says so for the profile: read only is mandatory, with a warning when the application holds write permissions it does not need (least privilege). For a profile with `AllowCertificateWrite=true` it says that writes are allowed only in a live validation campaign, without that warning.
- After the sign-in, the connected tenant and application (ClientId, AuthType) must be those of the profile.
- **One exception, for live validation campaigns on a test tenant** (`Tools\LiveValidation`): a profile with `AllowCertificateWrite=true` may write in a campaign. `Test-IbrApplicationWriteAllowed` needs `AuthMode=Certificate`, `Environment=Test`, `Usage=BackupAndRestore`, a TenantId GUID equal to the confirmed tenant and a ClientId, and refuses a tenant that a Production or BackupOnly profile of the configuration also targets (or a protected profile that names its tenant by domain). The campaign must have an allow list and a name prefix that starts with `IBR-TEST`; the standalone live tools stay refused. The session starts read only, only a planned write opens it, and the request layer checks the tenant, the application and AuthType before every write. A campaign without writes keeps the lock.
- **Known limit, token renewal**: an application token lasts about 24 hours (continuous access evaluation). Its automatic renewal is not validated: keep a campaign under 24 hours.
- `Invoke-IbrBackupJob` is what the scheduled task runs: sign-in, backup (encrypted with `Backup.Encryption=Certificate`, no password), integrity check of the archive, retention, sign-out.
- Retention (`Backup.Retention`): `KeepLast` keeps the newest N usable backups (Complete or CompletedWithWarnings), `KeepDays` keeps every backup younger than N days; a backup is removed only when no rule keeps it, the newest usable backup is always kept, nothing is removed when the new backup is not usable, Incomplete or unreadable backups older than the oldest kept usable backup are removed, interrupted `.partial` folders after one day.
- Exit codes: 0 usable backup; 2 Incomplete backup, failed verification, differences found by Compare, restore or rollback with errors; 3 sign-in or certificate failure; 4 encrypted archive failure (wrong password or certificate, damaged archive); 1 any other error.

Example task (run as the account that holds both certificates):

```text
pwsh.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File <folder>\SmartM365-IntuneBackupRecovery.ps1 -Action Backup -Tenant scheduled
```

### Compare

`Compare-IbrBackupSource` pairs the objects of two backups per type: by id when both come from the same tenant, then by the type match key. Each pair is Same or Changed; unpaired objects are OnlyInReference or OnlyInDifference. An object with a problem (damaged, missing or unreadable file) is NotCompared, with its problem: it is never said Same nor left out, and the command line ends with exit code 2. When it cannot be matched with the other side, a note says so. Assignments are compared by logical key for the same tenant only. The CLI (`-Action Compare -BackupPath ... [-CompareWith ...]`) and the GUI compare two backups, or a backup with the live tenant through a temporary, unencrypted read removed afterwards. `compare.json` and `compare.html` hold names, paths and counts, never property values.

## 11. Security

- No secret, token, certificate private key or full request body in logs, journals or reports. Redaction uses `secretProperties` from the catalog and a generic pattern list.
- Permission preflight before each action; the tool explains which permission or Intune role is missing.
- Delegated sign-in uses the browser with your own app registration (recommended), the Windows account broker (WAM) or a device code (command line); application sign-in uses a certificate from the current user or machine store. No client secret is supported.
- Explicit confirmation naming the target tenant before any write; production guard (section 8).
- Backups contain sensitive configuration (scripts, network names, architecture): stored in a configurable root outside the application folder, by default in the Documents folder of the user (`{{MyDocuments}}`, resolved by `Resolve-IbrPath`; the seal key and the acceptance of the terms stay in `%LOCALAPPDATA%`); AES-256-GCM encryption with a password or a certificate (section 7).
- Application (certificate) sign-in is read only, locked in the request layer. Only a live validation campaign on an opted-in test profile (`AllowCertificateWrite`) may write (section on certificate sign-in).
- Secret values (Include secrets) exist only inside encrypted archives and in memory during a restore.
- Tenant profiles carry `Usage` (`BackupOnly` sources are never written: read-only Graph session whatever the sign-in, write scopes refused, Plan/Restore/Rollback refused before any connection) `RequireEncryption` (no unencrypted backup at all; a Production profile without it is encrypted by default, and `None` needs the risks to be accepted for each run: window, or `-AcceptUnencryptedBackup`) and `BackupEncryption` (default encryption of the profile). Helpers `Get-IbrTenantProfileUsage`, `Test-IbrTenantProfileEncryptionRequired`, `Assert-IbrUnencryptedBackup`, `Resolve-IbrBackupEncryption`, `Test-IbrTenantProfileWritable` (Core) are used by the engine, the command line and the window.
- The folder is self-contained: modules are loaded from the tool folder only; the only external module is `Microsoft.Graph.Authentication`.

## 12. Graph client

- `Microsoft.Graph.Authentication` only (`Connect-MgGraph`, `Invoke-MgGraphRequest`), disconnecting any existing session before connecting.
- Retry on 429, 503 and 504 with `Retry-After`, exponential backoff otherwise, bounded attempts; each failure names the type, object and step.
- Pagination through `@odata.nextLink` everywhere.
- beta by default for Intune types (see matrix); the API version is part of every catalog entry.
- One connection at a time: backup connects to the source; restore connects only to the target (the source is the backup on disk).

## 13. Tests

| Level | Content | When |
| --- | --- | --- |
| Unit / contract (Pester, offline) | catalog validation, path evaluation, normalization, mapping rules, ambiguity detection, dependency graph and cycles, plan per mode, journal and resume logic, redaction | every change |
| Fixtures | anonymized JSON per type (contoso names, fake GUIDs), shaped after the documented Graph responses | with the offline tests |
| Windows (offline) | demonstration scenario of each window through the same functions as the buttons (`-Demo -SmokeTest`), masking, keyboard and table behavior | every change of a window |
| Live restore | per type, from fictitious backups: creation, update, assignments, mapping to the target ids, idempotence, post-restore validation, rollback | test tenant only, before a level is raised |

A type's validated level changes only with a recorded live restore result that meets the criteria of [COVERAGE-MATRIX.md](COVERAGE-MATRIX.md). Live scenarios run with `Tools\LiveValidation`: the scripts check the Test profile and the tenant id after sign-in, always run the dry run first and compare it with the expected actions and writes, then, with `-Execute` only, install a guard transport (through `Get-IbrGraphTransport` / `Set-IbrGraphTransport`) that refuses every write outside an open window and beyond the previewed count, on top of the engine write policy. Each scenario writes `summary.json` and `steps.jsonl` to an evidence folder outside the tool folder.

Run the offline tests with `pwsh -NoProfile -File .\Tests\SmartM365-IntuneBackupRecovery-RunTests.ps1` (Pester 5 or later). They never call Microsoft Graph: a fake transport serves `Tests\Fixtures\FakeTenant.json`. For restore tests, `Initialize-IbrFakeWritableGraph` turns the fixtures into a stateful fake tenant (create, update, delete, actions such as `assign`, `createInstance`, `updateDefinitionValues`), empty or with chosen groups for cross-tenant scenarios, with injectable errors for resume tests. The runner writes its result (count of tests, passed, failed, skipped, tool version, date) to `%LOCALAPPDATA%\SmartM365\IntuneBackupRecovery\TestResults\pester-summary.json`; the documents quote no fixed count.

### Static analysis

PSScriptAnalyzer (severity Warning and Error) reports no error (1.25.0, 114 files, 462 warnings, 2026-12-26). The remaining warnings are accepted:

| Rule | Count | Where | Why it is accepted |
| --- | --- | --- | --- |
| PSReviewUnusedParameter | 137 | adapter hooks, fake Graph transports, test helpers and test cases | The parameters are part of a fixed contract: every hook receives `Item` or `Object`, `Type` and `Context`, and every transport receives `Method`, `Uri` and `Body`, whether it uses them or not. |
| PSUseShouldProcessForStateChangingFunctions | 239 with the windows (next row), the tools and the tests | `New-*` helpers that only build in-memory objects (`New-IbrExportItem`, `New-IbrTypeResult`, `New-IbrGraphRequestException`, `New-IbrAuthException`, `New-IbrProtectionException`, `New-IbrPasswordProtection`, `New-IbrCertificateProtection`, `New-IbrArchiveKey`, `New-IbrChildWriteBody`, `New-IbrMapEntry`, `New-IbrReferenceMap`, `New-IbrPlanItem`, `New-IbrRestorePlan`, `New-IbrRunId`, `New-IbrJournalWriter`, test helpers); in-memory setters and cleaners (`Set-IbrMapResult`, `Set-IbrPlanBlocked`, `Set-IbrPathValue`, `Remove-IbrPathProperty`, `Remove-IbrWriteLinkProperty`, `Remove-IbrMissingSecretProperty`); module settings (`Set-IbrLogSink`, `Set-IbrLogPath`, `Set-IbrGraphSettings`, `Set-IbrGraphTransport`); `Update-IbrBackupSchema` (in-memory migration); `Remove-IbrPlainFile` and `Remove-IbrPlainFolder` (wipe the temporary plaintext copies the tool itself created); `Start-IbrSleep` | None of them changes a tenant or a user file. `-WhatIf` would have no meaning. Functions that write to a tenant or a file (`Invoke-IbrRestorePlan`, `Invoke-IbrRestoreRollback`, `Remove-IbrTargetObject`, `Save-IbrJsonFile`, `Export-IbrReferenceMap`) support ShouldProcess. |
| PSUseShouldProcessForStateChangingFunctions (windows) | 60 + 2 | helpers of the three windows that only change window state or build one (`Set-IbrGuiStatus`, `Set-IbrGuiBusy`, `Set-IbrGuiPlan`, `Update-IbrGui*`, `Start-IbrGuiJob`, `Stop-IbrGuiWorker`, `Start-IbrGui`, `New-IbrGui*Window`, `Set-IbrViewer*`, `Update-IbrViewer*`, `Set-IbrHomeStatus`...), and 2 in the shared splash screen | They change controls or the background runspace, never a tenant or a file. Tenant writes go through the engine functions, which support ShouldProcess, after the confirmations of the window. |
| PSAvoidUsingWriteHost | 22 | console tools of `Tools` and the test runner | Their output is for the person at the console; the engine does not use it. |
| PSAvoidGlobalVars, PSUseDeclaredVarsMoreThanAssignments | 18 + 24 | tests only | State shared with a stub during a test, or variables set in a Pester block and read in another one. |
| PSUseDeclaredVarsMoreThanAssignments | 1 | `$IbrViewerCatalog` (viewer) | Set in the background runspace and read by the jobs that run in it. |
| PSAvoidUsingEmptyCatchBlock, PSUseDeclaredVarsMoreThanAssignments | 7 + 1 | `SmartM365.GuiSplash.ps1` | Shared splash screen of the Smart product range, copied unchanged (and signed) from the other tools; fixed there, not here. |
| PSUseLiteralInitializerForHashtable | 1 | `$IbrPathSegments` (Core) | `@{}` ignores letter case; this cache of property paths must not. |
| PSUseSingularNouns | 12 | `ConvertTo-IbrGuiItems`, `Format-IbrLogLines`, `Add-IbrContentFiles`, `Add-IbrCatalogReferences`, `Set-IbrGraphSettings`, `Get-IbrGraphSettings`, `Get-IbrRetryDelaySeconds`, `Set-IbrViewerItems` | The plural names describe what the functions handle (several lines, files, references, a settings set, a number of seconds). Internal or test-only names; may be renamed later without impact. |

Any new warning of another rule, or a new occurrence outside these cases, is fixed before commit.
