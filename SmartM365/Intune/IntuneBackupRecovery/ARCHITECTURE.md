# Smart Intune Backup & Recovery - Architecture

Status: L1-B delivered (offline backup engine, tested with anonymized fixtures; no live validation yet). Last update: 2026-12-18. Companion document: [COVERAGE-MATRIX.md](COVERAGE-MATRIX.md).

## 1. Goals and principles

Smart Intune Backup & Recovery backs up the Intune configuration of a tenant and restores it, fully or partially, in the same tenant or in another tenant.

Principles:

1. **Restore reliability first.** Export is the easy part. The design is driven by restore: dependency order, reference mapping, safety, traceability and verification.
2. **A successful Graph call is not a successful restore.** Every restored object is read back and compared with the backup (post-restore validation).
3. **Honest coverage.** Each type has a validated support level (Full, Partial, ExportOnly). Untested types are never written to a tenant.
4. **Nothing is written without a reviewed plan.** Restore always runs: plan, review, confirmation naming the target tenant, pre-change snapshot, execution, validation, report.
5. **Nothing is deleted automatically.** The tool never deletes an object in the target, except during an explicit rollback of an object it created itself, confirmed object by object.
6. **One engine for the GUI and the CLI.** The WPF GUI only calls the engine modules.
7. **Standalone.** The folder runs when copied anywhere (PowerShell 7, `Microsoft.Graph.Authentication`), like Smart IntunePackager.

### PowerShell version

- **Technical minimum: PowerShell 7.5** (`#Requires -Version 7.5`). The engine parses Graph responses with `ConvertFrom-Json -DateKind String`, a parameter introduced in PowerShell 7.5. Without it, PowerShell converts ISO timestamps to `DateTime` and the saved objects no longer match what Graph returned.
- **PowerShell 7.4 is not supported.** Supporting it would need a separate JSON parser path (for example `System.Text.Json` with dates kept as strings) only for a version whose support ended on 2026-11-10.
- **Recommended: PowerShell 7.6 LTS.** PowerShell 7.4 and 7.5 both reached end of support on 2026-11-10 (they follow .NET 8 / .NET 9); 7.6 LTS is supported until 2028-11-14.
- Windows PowerShell 5.1 is not supported.

## 2. Folder layout

```text
IntuneBackupRecovery/
  SmartM365-IntuneBackupRecovery-GUI.ps1        WPF GUI
  SmartM365-IntuneBackupRecovery.ps1            CLI entry point (-Action Backup|Restore|Compare|Validate|Rollback)
  SmartM365.IntuneBackupRecovery.Core.psm1      config, logging, redaction, manifest, hashing, journal
  SmartM365.IntuneBackupRecovery.Graph.psm1     connection, requests, retry, pagination, permission check
  SmartM365.IntuneBackupRecovery.Catalog.psm1   catalog loading and validation
  SmartM365.IntuneBackupRecovery.Backup.psm1    backup service
  SmartM365.IntuneBackupRecovery.Restore.psm1   mapping, plan, dependency graph, execution, rollback
  SmartM365.IntuneBackupRecovery.Validate.psm1  normalization, comparison, post-restore validation
  Adapters/
    SmartM365.IntuneBackupRecovery.Adapter.Generic.psm1
    SmartM365.IntuneBackupRecovery.Adapter.<Name>.psm1
  Catalog/
    SmartM365.IntuneBackupRecovery.Catalog.json
  Migrations/                                   backup format migrations (schema N -> N+1)
  Tests/                                        Pester tests and anonymized fixtures
  SmartM365-IntuneBackupRecovery.config.json.template
  SmartM365.GuiSplash.ps1, SmartM365.GuiUpdateCheck.ps1/.psd1, WorkplaceCloudHub.ico, WorkplaceCloudHub-lockup-WPF.png
  Start-SmartM365-IntuneBackupRecovery-GUI.cmd
  README.md, COVERAGE-MATRIX.md, ARCHITECTURE.md
```

Backups, journals, logs and mapping files are written outside the tool folder (configurable root) and are never committed.

## 3. Layers

```text
GUI (WPF)  /  CLI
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

The catalog describes each type declaratively. The adapter named in the catalog implements the behaviour.

```json
{
  "catalogVersion": "0.1.0",
  "types": [
    {
      "key": "DeviceCompliancePolicy",
      "displayName": "Compliance policies",
      "domain": "Compliance",
      "adapter": "Compliance",
      "api": "beta",
      "collectionPath": "/deviceManagement/deviceCompliancePolicies",
      "itemExpand": "scheduledActionsForRule($expand=scheduledActionConfigurations),assignments",
      "readPermissions": ["DeviceManagementConfiguration.Read.All"],
      "writePermissions": ["DeviceManagementConfiguration.ReadWrite.All"],
      "matchKey": ["displayName", "@odata.type"],
      "readOnlyProperties": ["id", "createdDateTime", "lastModifiedDateTime", "version"],
      "generatedProperties": ["id", "createdDateTime", "lastModifiedDateTime", "version"],
      "secretProperties": [],
      "references": [
        { "path": "scheduledActionsForRule[].scheduledActionConfigurations[].notificationTemplateId", "targetType": "NotificationMessageTemplate" },
        { "path": "scheduledActionsForRule[].scheduledActionConfigurations[].notificationMessageCCList[]", "targetType": "Group" },
        { "path": "deviceCompliancePolicyScript.deviceComplianceScriptId", "targetType": "DeviceComplianceScript" },
        { "path": "roleScopeTagIds[]", "targetType": "ScopeTag" }
      ],
      "assignments": { "mode": "AssignAction", "path": "assign", "bodyProperty": "assignments" },
      "excludeWhen": [],
      "supportTarget": "Full",
      "supportValidated": "None",
      "knownLimitations": ["MTD connector required when a threat level is set"]
    }
  ]
}
```

Rules:

- `supportValidated` is the only value used at run time to allow writes. `None` means restore is refused (ExportOnly behaviour). It is raised only after a recorded test (L3/L4), in the catalog and in the matrix together.
- `references` lists every ID inside the object body that points to another object. This drives the dependency graph and the mapping. Paths use a simple syntax (`a.b[].c`), evaluated by the Core module.
- `secretProperties` lists values that are exported (when Graph allows it) and must be redacted in logs and reports.
- `knownLimitations` are shown in the plan and turn a post-restore difference into **Partial** instead of **Failed** when the difference is on a documented property.
- The catalog is validated at load time (schema, unique keys, known adapters, reference target types exist). A broken catalog stops the tool.

## 5. Adapter contract

All adapters expose the same functions. The Generic adapter implements them for simple CRUD types; specialized adapters reuse Generic and override only what differs.

| Function | Input | Output |
| --- | --- | --- |
| `Export-IbrObject` | type, Graph context | list of backup items (body, assignments, side files such as script content or icons) |
| `Test-IbrBackupItem` | backup item | validation result: schema, required properties, known limitations found (for example secrets missing) |
| `Get-IbrObjectReference` | backup item | list of references (path, source ID, target type) |
| `Find-IbrTargetObject` | backup item, target tenant | existing object(s) matched by the match key, with ambiguity flag |
| `New-IbrRestorePlanItem` | backup item, mapping, conflict mode, target match | plan item: action (Create, Update, Skip, AssignOnly, Blocked), reason, reversibility |
| `Invoke-IbrRestore` | plan item, mapping | operation result: target ID, Graph responses (redacted), warnings |
| `Invoke-IbrAssignmentRestore` | plan item, mapping | assignment operation result |
| `Get-IbrTargetState` | type, target ID | current object as the adapter exports it (used for snapshot and validation) |
| `ConvertTo-IbrComparable` | object | normalized object: generated and read-only properties removed, references replaced by logical keys, arrays sorted where order is not meaningful |

Specialized adapters planned for v1:

| Adapter | Types | What differs from Generic |
| --- | --- | --- |
| Generic | Scope tags, filters, app categories, update profiles, notification templates, imported ADMX (export), WIP (export) | - |
| DeviceConfiguration | Template-based profiles, update rings | subtypes, encrypted OMA-URI values, certificate navigation references |
| SettingsCatalog | Settings Catalog, endpoint security (new), compliance Settings Catalog, device preparation | paginated settings, full PUT on update, template and setting definition checks in the target |
| AdminTemplates | Administrative templates | definition values and presentations, `updateDefinitionValues`, imported ADMX ID remapping |
| EndpointSecurityIntents | Legacy intents and baselines | `createInstance` from template, template version check |
| Compliance | Compliance policies | scheduled actions at creation and update |
| Scripts | PowerShell, shell, remediations, custom attributes, compliance scripts | per-item content read, side files, run schedules in assignments |
| Autopilot | Autopilot deployment profiles | assignments created one by one |
| EnrollmentConfiguration | Enrollment Status Page | default object update only, priority, blocking app references |
| Apps | Mobile apps and relationships | apps with content and store-synced apps are ExportOnly (never created incomplete, never assigned), async publishing, relationships after all apps |
| AppProtection | App protection, managed app configuration | `targetApps` after creation |
| AppConfiguration | Managed device app configuration | targeted app IDs, platform payloads |

Contract tests run every adapter against fixtures: export then normalize gives a stable result; plan items are produced for each conflict mode; references found match the catalog.

## 6. References, mapping and dependency graph

### Reference kinds

Group, ScopeTag, AssignmentFilter, App, AppCategory, NotificationMessageTemplate, DeviceComplianceScript, CertificateProfile, GroupPolicyDefinition / Presentation (imported ADMX only), SettingsTemplate (must exist, not created).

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
  "schemaVersion": 1,
  "sourceTenantId": "...",
  "targetTenantId": "...",
  "updated": "2026-12-18T10:00:00Z",
  "entries": [
    { "kind": "Group", "sourceId": "...", "sourceName": "...", "targetId": "...", "targetName": "...", "method": "Manual" }
  ]
}
```

`method` is `Id`, `Name`, `NameAndProperties`, `CreatedInRun` or `Manual`. A saved mapping is re-checked against the target at every run (target ID still exists, name unchanged); a stale entry becomes ambiguous again.

### Dependency graph

- Nodes: selected backup items. Edges: references from `Get-IbrObjectReference`, plus implicit edges from the catalog layers (for example assignments after every object).
- Topological sort gives the execution order. A cycle stops planning and is shown with the objects involved; the only known legitimate cycle (app supersedence pairs) is handled by creating apps first and relationships in a later step.
- A reference to a type that is not selected and not found in the target is reported as **missing reference** before execution.

## 7. Backup format and versioning

```text
<BackupRoot>/<TenantId>/<yyyyMMdd-HHmmss>/
  manifest.json
  references.json            ID -> display name for groups, filters, scope tags, apps, templates
  <TypeKey>/<SafeName>__<Id>.json
  <TypeKey>/<SafeName>__<Id>.assignments.json
  <TypeKey>/<SafeName>__<Id>.<ps1|sh|png|admx|adml>
```

`manifest.json`:

```json
{
  "backupSchemaVersion": 1,
  "toolName": "Smart Intune Backup & Recovery",
  "toolVersion": "1.0.0",
  "catalogVersion": "0.1.0",
  "createdUtc": "2026-12-18T10:00:00Z",
  "tenantId": "...",
  "tenantDisplayName": "...",
  "account": "delegated user or application id",
  "types": [
    { "key": "DeviceCompliancePolicy", "api": "beta", "count": 12, "supportTargetAtBackup": "Full", "supportValidatedAtBackup": "None", "errors": 0 }
  ],
  "files": [ { "path": "DeviceCompliancePolicy/...json", "sha256": "..." } ],
  "secretsIncluded": false,
  "encryption": null
}
```

- **Integrity**: every file hash is checked when a backup is opened; a mismatch blocks restore of the affected items.
- **Versioning**: `backupSchemaVersion` is the format of the folder; `catalogVersion` is the type definitions used. The tool reads older backups through `Migrations/` scripts (schema N to N+1, applied in memory, never rewriting the original backup). A backup newer than the tool is refused with a clear message.
- **API drift**: each type records the API version used. When restoring an old backup, the adapter checks the target with the current catalog (template exists, setting definitions exist, subtype still creatable) and reports drift in the plan instead of failing during execution.
- **Secrets**: up to L4, secrets are never exported; values Graph hides are recorded as missing secrets in the item metadata. The opt-in **Include secrets** option arrives in L5 with encryption: off by default, refused unless the backup is encrypted, limited to values Graph really returns. The manifest then says `secretsIncluded: true`. Secret values are never shown in the GUI, logs or reports.
- **Encryption (L5)**: optional AES-256-GCM encrypted archive of the backup folder, key derived from a passphrase (PBKDF2, high iteration count) or protected by a certificate. .NET built-in only.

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

Per-object overrides: Skip, Create, Update, Copy, AssignOnly. Objects at validated level ExportOnly or None are always Skip with the reason shown.

### Production guard

The configuration marks tenant profiles with `Environment = Production | Test`. Any write to a Production tenant requires an extra explicit confirmation in the GUI and `-ConfirmProductionTenant <tenantId>` in the CLI. Restore tests are run on test tenants only.

## 9. Transaction journal

Every restore run writes a journal (JSON Lines, one record per state change) next to its report:

```json
{
  "runId": "20261218-100000-3f2a",
  "seq": 42,
  "timestampUtc": "2026-12-18T10:02:11.123Z",
  "phase": "Execute",
  "operation": "UPDATE",
  "typeKey": "DeviceCompliancePolicy",
  "sourceId": "...",
  "targetIdBefore": "...",
  "targetIdAfter": "...",
  "preStateFile": "snapshot/DeviceCompliancePolicy/...json",
  "preStateSha256": "...",
  "requestSummary": "PATCH deviceCompliancePolicies/{id} (12 properties)",
  "status": "Succeeded",
  "httpStatus": 204,
  "error": null,
  "reversibility": "Reversible",
  "undo": "PATCH with pre-state, then scheduleActionsForRules with pre-state actions"
}
```

- `operation`: `CREATE`, `UPDATE`, `ASSIGN`, `RELATIONSHIP`, `TARGET_APPS`, `PRIORITY`, `ROLLBACK_DELETE`, `ROLLBACK_UPDATE`, `ROLLBACK_ASSIGN`.
- A record is written with `status = Started` before the Graph call and completed after it, so an interruption leaves a visible incomplete operation.
- No secret value, token or full request body is written; only a summary. Snapshots that contain secrets follow the backup secret and encryption rules.
- `reversibility`:

| Value | Meaning | Example |
| --- | --- | --- |
| Reversible | The tool can undo it and verify the result | update of a policy with a complete pre-state; assignment change |
| ReversibleWithConfirmation | Undo means deleting an object created by this run | created policy |
| ManualOnly | The tool cannot restore the previous state exactly | update where the pre-state contains secrets not exported; app with content |
| NotReversible | No previous state exists or Graph cannot write it back | priority changes on default objects when the original order cannot be rebuilt |

### Resume after interruption

`-Action Restore -ResumeRunId <runId>` reloads the plan and journal. Completed operations are skipped. Operations left in `Started` are checked against the target (does the created object exist, does the updated object match the planned state) before being retried or marked done. The plan must not have changed; otherwise a new run is required.

### Rollback

`-Action Rollback -RunId <runId>` (and a GUI screen) builds a rollback plan from the journal, in reverse order:

- `UPDATE` / `ASSIGN`: write back the pre-state snapshot through the adapter, then validate it against the snapshot.
- `CREATE`: delete the created object only after an object-by-object confirmation; never in bulk without review.
- `ManualOnly` and `NotReversible`: listed with the manual steps, never attempted.

Rollback is itself journaled and validated. It is never started automatically after a failure.

## 10. Post-restore validation

After execution, every restored object is read back with `Get-IbrTargetState`, normalized with `ConvertTo-IbrComparable` on both sides, and compared with the backup item (with references replaced by their mapped logical keys).

| Status | Rule |
| --- | --- |
| **Verified** | No difference outside generated properties; assignments match the mapped assignments |
| **Partial** | Differences only on documented limitations (secrets not exported, content not uploaded, references skipped by the operator, properties Graph ignores on write listed in the catalog) |
| **Failed** | Graph error, object missing after creation, or any undocumented difference |

Each Partial and Failed result lists the property paths that differ. Undocumented differences found during tests are the main input to raise or lower a type's validated level, or to add a documented limitation to the catalog and the matrix.

The same comparison engine is used by **Compare** (backup to tenant, backup to backup).

## 11. Security

- No secret, token, certificate private key or full request body in logs, journals or reports. Redaction uses `secretProperties` from the catalog and a generic pattern list.
- Reports can be produced in **masked** mode (names of groups and objects replaced by short hashes) for sharing.
- Permission preflight before each action; the tool explains which permission or Intune role is missing.
- Delegated sign-in uses a dedicated app registration (browser flow, no WAM), application sign-in uses a certificate from the current user or machine store. No client secret is supported.
- Explicit confirmation naming the target tenant before any write; production guard (section 8).
- Backups contain sensitive configuration (scripts, network names, architecture): stored in a configurable root outside the repository; encryption available in L5.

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
| Fixtures | anonymized JSON per type (contoso names, fake GUIDs), shaped after the documented Graph responses | L1-B; refreshed from a test tenant export after the live read validation |
| Live read | backup of the test tenant with a dedicated app registration and minimal read permissions, file and manifest checks | separate step after L1-B, when a test tenant is provided |
| Live restore | same-tenant restore per type, post-restore validation, rollback test | L3, on test tenant only |
| Live cross-tenant | backup A, restore B, mapping, validation | L4, two test tenants |

A type's validated level changes only with a recorded live restore result.

Run the offline tests with `pwsh -NoProfile -File .\Tests\SmartM365-IntuneBackupRecovery-RunTests.ps1` (Pester 5 or later). They never call Microsoft Graph: a fake transport serves `Tests\Fixtures\FakeTenant.json`.

### Static analysis

PSScriptAnalyzer (severity Warning and Error) reports no error. The remaining warnings are accepted:

| Rule | Count | Where | Why it is accepted |
| --- | --- | --- | --- |
| PSReviewUnusedParameter | 33 | adapter hooks (12), fake Graph transports in tests (21) | The parameters are part of a fixed contract: every `AfterItemRead` hook receives `Item`, `Type` and `Context`, and every transport receives `Method`, `Uri` and `Body`, whether it uses them or not. |
| PSUseShouldProcessForStateChangingFunctions | 12 | `New-*` helpers that only build in-memory objects (`New-IbrExportItem`, `New-IbrTypeResult`, `New-IbrGraphRequestException`, test helpers); module settings (`Set-IbrLogSink`, `Set-IbrLogPath`, `Set-IbrGraphSettings`, `Set-IbrGraphTransport`); `Remove-IbrPathProperty` (removes a property from an in-memory copy); `Start-IbrSleep` | None of them changes a tenant or a file. `-WhatIf` would have no meaning. Functions that write files (`Save-IbrJsonFile`) support ShouldProcess. |
| PSUseSingularNouns | 6 | `Format-IbrLogLines`, `Add-IbrContentFiles`, `Add-IbrCatalogReferences`, `Set-IbrGraphSettings`, `Get-IbrGraphSettings`, `Get-IbrRetryDelaySeconds` | The plural names describe what the functions handle (several lines, files, references, a settings set, a number of seconds). Internal or test-only names; may be renamed later without impact. |

Any new warning of another rule, or a new occurrence outside these cases, is fixed before commit.

## 14. Delivery lots

| Lot | Content |
| --- | --- |
| L1-A | This document and the coverage matrix (review only) |
| L1-B | Core, Graph client, catalog v0.1, Generic + specialized export paths, backup CLI, manifest and integrity, offline tests with anonymized fixtures |
| L1-C | Live read validation on a test tenant (read-only), matrix Verified column updated |
| L2 | GUI: connection, backup, explorer (search, filters), log |
| L3 | Same-tenant restore: modes, plan, snapshot, journal, resume, post-restore validation, report; first validated levels |
| L4 | Cross-tenant: mapping engine, ambiguity handling, mapping file |
| L5 | Compare, certificate CLI and scheduled backups, retention, encryption, rollback UI, format migrations |
| L6 | Demo mode, README, release, product page |
