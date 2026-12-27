# Global live validation campaign (Test tenant only)

The global campaign checks the 41 catalog types against a test tenant in one Microsoft Graph session: backup, restore, compare, post-restore validation and rollback of fictitious objects named `IBR-TEST - G ...`. It never changes a support level: `supportValidated` is changed by hand, type by type, against the criteria of [COVERAGE-MATRIX.md](../../Docs/COVERAGE-MATRIX.md).

Prepare is offline. The campaign runs with `Tools\LiveValidation\SmartM365-IntuneBackupRecovery-LiveCampaign.ps1`, only on the test tenant and only with `-AllowWrite`.

## Files

| File | Content |
| --- | --- |
| `SmartM365.IntuneBackupRecovery.GlobalCampaign.psm1` | Data set of the 41 types, synthetic routes, campaign generator, write plan, global report. |
| `SmartM365-IntuneBackupRecovery-GlobalCampaign.ps1` | `-Action Prepare` (offline: backups, campaign file and write plan, in the output folder) and `-Action Report`. |

## Data set

- 23 types written (create, update, assignments merge and replace, round trip, rollback), 8 export-only types (6, 27, 28, 32, 33, 36, 39, 40: the preflight must show the plan Blocked, nothing is written), 9 types backed up only (34, 35, 37, 38, 41: their restore has its own campaign; 17, 23, 30: they need a template, a device group or an app that the fictitious prerequisites do not provide; 22: Intune refuses a name with a hyphen, so the campaign prefix cannot be used), 1 type in dry run only (9, expedited quality update: the release must be one that Intune offers at that time).
- Synthetic backups made by the real backup engine: G1 (creation, no assignment), G2 (update), G3 (two assignments, with filter or exclusion), G4 (one assignment). The source ids are fictitious; groups, filter and scope tag are mapped by name to the IBR-TEST prerequisites of the target.
- Dependencies: NotificationMessageTemplate before CompliancePolicy, AppCategory before AppWithoutContent. A type whose dependency is left out is left out too. Rollbacks run in reverse order.
- Enrollment Status Page: post-restore validation Partial accepted on creation (Intune shifts the priority of the other pages); the reason is in the campaign file and in the report.

## Guarantees of a run

- One sign-in, tenant checked before each step, disconnected at the end (also after an error).
- Every write step follows its dry run with the same parameters; the dry run must show exactly the expected actions and writes.
- Allow list: each write is checked before it is sent (method and path; `{id}` must be an object created by the campaign). The name of every created or renamed object must start with the campaign prefix; an `@odata.id` reference must point to an object created by the campaign. Objects outside the prefix are never selected.
- Registry `created-objects.json`: each creation and deletion, with type, collection, name and step.
- Stop at the first step that does not pass; no write is repeated; no automatic rollback. `manual-rollback.md` lists the objects left, in reverse creation order, with the DELETE to review and run by hand.
- Read-only preflight (`-PreflightOnly`): baseline backup, one creation dry run per type (G1) and one creation dry run with assignments per assignable type (G3: groups, filter and scope tag of the target mapped by name). The campaign file carries `continueAfterDryRunProblem` (refused in a campaign with a write step): a dry run that does not match its expectations is recorded and the other dry runs still run, so the report covers every type. Any request other than GET, an expired session or another tenant still stops it.
- HTTP 429 and 503: retried by the engine within its retry budget (a 429 write is not applied by Graph and is not counted). Another error stops the campaign.

## Resume after an interruption

```powershell
pwsh -NoProfile -File .\Tools\LiveValidation\SmartM365-IntuneBackupRecovery-LiveCampaign.ps1 -CampaignFile <campaign.json> -ConfirmTenant <test tenant id> -AllowWrite -Resume <evidence>\campaign.json -ResumeFrom <scenario>
```

The resume is refused when the tenant, the campaign name or the plan (SHA-256 of the campaign file) changed, when the journal of a passed step changed, when an object of the registry is no longer in the expected state (present, or deleted), when the interrupted step sent writes (its result is uncertain: check it by hand), and when `-ResumeFrom` is not the scenario the tool names. It restarts at the dry run of the first step that did not pass; passed steps are not run again.

## Interrupted and resumed restores (criterion F5)

`New-IbrGlobalResumeCampaign` builds a separate campaign from the G1 backup: one pair per adapter family of the Partial types. Per pair, the first objects are created and validated, the creation POST of a second object of another collection (a higher restore layer) is refused by the engine write policy before it is sent (`expectedNotSent`), the run is resumed from its saved plan (`resumeRunFolder`: only the missing object is created, the first ones are validated again and never created twice, idempotence), then every creation of the run is rolled back and verified. A final backup is compared with the baseline. A pair is one unit: the first failure stops the campaign. Offline tests: `Tests\SmartM365-IntuneBackupRecovery-ResumeCampaign.Tests.ps1`.

## Commands

```powershell
# Offline: backups, campaign file and write plan
pwsh -NoProfile -File .\Tools\GlobalCampaign\SmartM365-IntuneBackupRecovery-GlobalCampaign.ps1 -Action Prepare -Tenant test -ConfirmTenant <test tenant id> -PrerequisiteInventory <inventory.json> -OutputFolder <folder>
# Read-only first pass: baseline backup and preflight dry runs, no write
pwsh -NoProfile -File .\Tools\GlobalCampaign\SmartM365-IntuneBackupRecovery-GlobalCampaign.ps1 -Action Prepare -Tenant test -ConfirmTenant <test tenant id> -PrerequisiteInventory <inventory.json> -OutputFolder <folder> -PreflightOnly
# Global report again from the evidence of a run
pwsh -NoProfile -File .\Tools\GlobalCampaign\SmartM365-IntuneBackupRecovery-GlobalCampaign.ps1 -Action Report -CampaignFile <folder>\campaign.json -SummaryFile <evidence>\campaign.json
```

## Report

`campaign-report.md`, `campaign-report.json` and `types\<TypeKey>.json`, per type: Backup, Restore, Compare, Validate and Rollback results; operations passed, not run, blocked, refused as expected and not applicable; writes sent (ids replaced by `{id}`); Graph limitations of the catalog; permissions of the type; objects left.

## Offline tests

`Tests\SmartM365-IntuneBackupRecovery-GlobalCampaign.Tests.ps1` runs the full campaign on the stateful fake tenant and covers dependencies, export-only types, HTTP 400, 403, 429 and 503, interruption and resume, writes outside the allow list, missing and ambiguous references, secrets and assignments. The fake computes `templateFamily` from the template id and answers the setting definitions, as Graph does.
