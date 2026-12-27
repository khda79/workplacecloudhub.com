# Live validation tools (Test tenant only)

Guarded scripts for live validation scenarios (levels and criteria: [COVERAGE-MATRIX.md](../../Docs/COVERAGE-MATRIX.md)): restore, rollback and read-only verification on a tenant profile marked `Environment=Test`. They call the engine functions of the tool (plan, change preview, restore, rollback, journal) and add the checks of a validation run. They never replace the CLI or the window for normal use.

| Script | Does | Writes |
| --- | --- | --- |
| `SmartM365-IntuneBackupRecovery-LiveRestore.ps1` | Plan, change preview and setting definition check from a backup, compared with the expected actions and writes; with `-Execute`, the restore, the check of the writes sent, the post-restore validation, an idempotence run and the prerequisite check. | Only with `-Execute`, only the previewed writes. |
| `SmartM365-IntuneBackupRecovery-LiveRollback.ps1` | Rollback dry run of a restore run folder, compared with the expected operations and writes, journal SHA-256 checked; with `-Execute`, the rollback, then a new read of the tenant for every rolled back operation. | Only with `-Execute`, only the previewed writes. |
| `SmartM365-IntuneBackupRecovery-LiveVerify.ps1` | Read-only check of the rolled back operations of a run (object absent or equal to its snapshot) and of the prerequisites; with `-AppendReconciliation`, appends a reconciliation entry to the journal for each failed verification that the tenant now confirms. | No Graph write. The journal is appended to (never rewritten), after confirmation. |

`SmartM365.IntuneBackupRecovery.LiveValidation.psm1` holds the shared checks. Offline tests: `Tests\SmartM365-IntuneBackupRecovery-LiveValidation.Tests.ps1` (run by the test runner).

## Guards

- **Profile**: the `-Tenant` profile must be `Environment=Test`, delegated, and not `BackupOnly`. A Production or BackupOnly profile is refused before any sign-in.
- **Tenant id**: `-ConfirmTenant` takes the tenant GUID (the profile may hold a domain). After sign-in the connected tenant must be that GUID; otherwise the script signs out and stops. A failed or canceled sign-in is never retried.
- **Source**: an encrypted archive is refused, and a backup whose tenant is the tenant of a Production or BackupOnly profile is refused (no production configuration to the test tenant).
- **Dry run first, always**: the same session runs the dry run before any write. The actions (`Action:TypeKey`, for example `Create:SettingsCatalogPolicy`) and the writes (`POST /beta/deviceManagement/configurationPolicies`, `<new id>` for the id of an object the run creates) must be exactly the expected ones, and nothing may be Blocked. Any difference stops the scenario with nothing written.
- **Writes**: without `-Execute` nothing is written. With `-Execute`, two layers refuse every other write: the engine write policy, set from the change preview, and a guard transport that lets writes through only while a write window is open and only up to `-MaxWrites` (default: the number of expected writes). A `DELETE` with a body or a query is refused. The session is read only outside the window.
- **Verification**: every write sent is compared with the preview; each created, updated or assigned object is read back (post-restore validation); each rollback is checked by a new read of the tenant (absent on HTTP 404, or HTTP 400 `ResourceNotFound` on the read of that id). A journal status or `AlreadyRolledBack` is never taken as proof.
- **Prerequisites**: with `-PrerequisiteInventory` (inventory of `Tools\TestPrerequisites`), the IBR-TEST groups, filter and scope tag are read before and after; any change stops the scenario as Failed.
- **Journal**: the rollback refuses to start when the journal SHA-256 differs from `-ExpectedJournalSha256`; after the rollback the earlier journal bytes must be unchanged (append only).
- **Evidence**: each run writes `steps.jsonl`, `summary.json` (status, problems, requests sent, prerequisites before and after) and its log to `<OutputRoot>\<tenant id>\<yyyyMMdd-HHmmss>-<scenario>\`. The default `OutputRoot` is `LiveValidation` next to the `Runs` folder of the configuration, never inside the tool folder. No secret value, token or request body is written.

Statuses: `DryRunPassed` (exit 0), `Passed` (exit 0), `Failed` (exit 2: a check after a write failed), `Stopped` (exit 1: a check before any write failed, nothing written), exit 3 for a sign-in failure.

## Examples

Placeholders only: `<test tenant id>`, `<backup folder>`, `<run folder>`, `<inventory file>`, `<sha256>`.

```powershell
# 1. Dry run of a creation (no write)
pwsh -NoProfile -File .\Tools\LiveValidation\SmartM365-IntuneBackupRecovery-LiveRestore.ps1 -Tenant test -ConfirmTenant <test tenant id> -BackupPath <backup folder> -Scenario sc-create -IncludeType SettingsCatalogPolicy -ExpectedAction 'Create:SettingsCatalogPolicy' -ExpectedWrite 'POST /beta/deviceManagement/configurationPolicies', 'POST /beta/deviceManagement/configurationPolicies/<new id>/assign' -PrerequisiteInventory <inventory file>

# 2. Same command with -Execute, after review of the dry run summary
pwsh -NoProfile -File .\Tools\LiveValidation\SmartM365-IntuneBackupRecovery-LiveRestore.ps1 ... -Execute

# 3. Rollback dry run, then -Execute with the same expectations
pwsh -NoProfile -File .\Tools\LiveValidation\SmartM365-IntuneBackupRecovery-LiveRollback.ps1 -Tenant test -ConfirmTenant <test tenant id> -RunFolder <run folder> -ExpectedOperation 'CREATE:SettingsCatalogPolicy' -ExpectedWrite 'DELETE /beta/deviceManagement/configurationPolicies/<id>' -ExpectedJournalSha256 <sha256> -PrerequisiteInventory <inventory file>

# 4. Read-only check of a run after a rollback
pwsh -NoProfile -File .\Tools\LiveValidation\SmartM365-IntuneBackupRecovery-LiveVerify.ps1 -Tenant test -ConfirmTenant <test tenant id> -RunFolder <run folder> -PrerequisiteInventory <inventory file>
```

`-AcceptPartial` accepts a post-restore validation `Partial` (objects built to carry a secret). `-SkipIdempotence` skips the second run (only when the scenario writes a copy). `-Seq` and `-RefSeq` limit the rollback or the check to some journal entries.

Every real run starts with the dry run: read its summary before you add `-Execute`.

## Campaign: one sign-in for several scenarios

`SmartM365-IntuneBackupRecovery-LiveCampaign.ps1` runs the steps of a campaign file in one PowerShell process with one Microsoft Graph sign-in (module `SmartM365.IntuneBackupRecovery.LiveCampaign.psm1`, same scenario functions as the three tools above).

- Offline, before the sign-in: tools and parameters checked, scenario names unique (a step never runs twice), and each step that writes needs `-AllowWrite`, `maxWrites` of at least 1, its `expectedWrite` (and `expectedAction` for a restore, `expectedJournalSha256` for a rollback) and `afterDryRun`, the scenario of a dry run earlier in the campaign with the same tool and the same parameters. The scopes of all steps are joined: the one sign-in asks for every permission the campaign needs, consent already given is reused.
- Before each step: the Graph session is still signed in to `confirmTenant` (exit code 4, `SessionExpired`, when it is gone). A write step also runs only when its dry run passed in this campaign, and still makes its own dry run in the same session before writing.
- Each step has its own evidence folder, log, guard and write policy limited to its planned writes; the campaign folder holds `campaign.json` and the campaign log.
- The campaign stops at the first step that does not pass. No step is repeated, no write is retried, no new sign-in happens during a campaign (an expired session or an HTTP 401 stops it). The session is disconnected at the end.
- Placeholders use the results of earlier steps: `{{runFolder:<scenario>}}`, `{{journalSha256:<scenario>}}` (taken when that step ended), `{{summary:<scenario>}}`, `{{targetId:<scenario>[:<type>]}}`, `{{backupPath:<scenario>}}` (backup made by a `Backup` step).
- `Backup` steps (read only, write limit 0) back up the selected types, check the integrity, the objects expected present or absent (`expectPresent`, `expectAbsentPrefix`) and compare with an earlier backup (`compareWith`: every object outside the campaign prefix must be the same).
- App packages: a `Restore` step with `packages: true` creates the Windows apps with their package, a `Backup` step with `packageSource` (folder of the `.intunewin`, MSI and MSIX files) saves them and checks `expectPackage` (`"<app name>|<status>"`). Both need `-PackageStore` and `-PackagePassword`; the password is never written to a file. `expectedNotSent` that starts with the commit of a content file stops the upload after its first block, for a resume test. `{{targetId:<scenario>:<type>:<n>}}` is the n-th object a step wrote.
- A campaign may carry `namePrefix`, `allowList` (method and path patterns, `{id}` = object created by the campaign) and `types`. Each write is then checked before it is sent: allow list, campaign registry (`created-objects.json`), name prefix and `@odata.id` targets. The writes really sent by each step are compared with the allow list afterwards. `manual-rollback.md` lists the objects left (never executed by the tool).
- `continueAfterDryRunProblem: true` (only in a campaign without any write step): a restore dry run that does not match its expectations is recorded (status `CompletedWithProblems`, exit code 1) and the next steps run. A request other than GET, an expired session, another tenant or a failed backup still stops the campaign.
- `-Resume <evidence>\campaign.json -ResumeFrom <scenario>` resumes an interrupted campaign after checks (same tenant, campaign and plan, journals of passed steps unchanged, registry objects in their expected state, no write sent by the interrupted step); see `Tools\GlobalCampaign\README.md`.

```json
{
  "name": "appcategory",
  "tenant": "test",
  "confirmTenant": "<test tenant id>",
  "prerequisiteInventory": "<inventory file>",
  "steps": [
    { "tool": "Restore", "scenario": "d1-dry", "backupPath": "<backup folder>", "mode": "MissingOnly", "includeKey": ["AppCategory|<source id>"], "expectedAction": ["Create:AppCategory"], "expectedWrite": ["POST /beta/deviceAppManagement/mobileAppCategories"] },
    { "tool": "Restore", "scenario": "d1", "afterDryRun": "d1-dry", "execute": true, "maxWrites": 1, "backupPath": "<backup folder>", "mode": "MissingOnly", "includeKey": ["AppCategory|<source id>"], "expectedAction": ["Create:AppCategory"], "expectedWrite": ["POST /beta/deviceAppManagement/mobileAppCategories"] },
    { "tool": "Verify", "scenario": "d1-verify", "runFolder": "{{runFolder:d1}}", "prerequisiteBaseline": "{{summary:d1-dry}}" }
  ]
}
```

```powershell
pwsh -NoProfile -File .\Tools\LiveValidation\SmartM365-IntuneBackupRecovery-LiveCampaign.ps1 -CampaignFile <campaign file> -ConfirmTenant <test tenant id> -AllowWrite
```

Exit codes: 0 Passed, 1 Stopped, 2 Failed, 3 sign-in failed or canceled (not retried), 4 session expired.

`New-IbrLiveTypeCampaign` builds the D1 to D5 campaign of one object (create, update and its rollback when an update backup is given, rollback of the creation, read-only check), every write expected on the id created by D1:

```powershell
Import-Module .\Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveCampaign.psm1
$document = New-IbrLiveTypeCampaign -Name scopetag -Tenant test -ConfirmTenant <test tenant id> -TypeKey ScopeTag -SourceId <source id> -CollectionPath /beta/deviceManagement/roleScopeTags -CreateBackup <backup folder> -UpdateBackup <changed backup folder> -PrerequisiteInventory <inventory file>
Set-Content <campaign file> (ConvertTo-Json $document -Depth 8)
```

## Cleanup of an earlier run (registryFrom)

`registryFrom` names the `created-objects.json` of an earlier campaign. It needs an allow list; `{id}` then only matches the ids of that registry that are still Present, checked before the sign-in. After the sign-in, before any write, each registered object is read: it must exist with the recorded name (Present) or be absent (Deleted). `registryExpect` (a list of `id`, `properties`, optional `assignmentGroupIds`) adds a read-only check of the expected property values and assignment groups of those objects before any write; what was read is saved in `registry-state.json`. `registryProbe` (deviceManagement paths only) adds diagnostic reads, GET only, saved as they are, page by page, in `registry-probe.json`, before the expected state is checked. It cannot be combined with `-Resume`. The idempotence check reads the target again (GET only, `idempotenceAttempts`, `idempotenceDelaySeconds`) only while the change left is the creation of an object the same step created; a Graph error or a blocked plan fails at once.

## Campaigns with a certificate sign-in (test tenant only)

A campaign can run without an administrator at the keyboard, with an application sign-in. Use a separate tenant profile, reserved for one test tenant:

```json
"test-app": { "TenantId": "<GUID>", "AuthMode": "Certificate", "ClientId": "<app id>", "CertificateThumbprint": "<thumbprint>", "Environment": "Test", "Usage": "BackupAndRestore", "AllowCertificateWrite": true }
```

Writes are accepted only when all of this is true, otherwise nothing is sent:

- the profile has `AllowCertificateWrite=true` and its TenantId GUID is the `confirmTenant` of the campaign;
- no Production or BackupOnly profile of the configuration targets the same tenant (their TenantId must be a GUID);
- the campaign has an `allowList` and a `namePrefix` that starts with `IBR-TEST`;
- the connected tenant, application and AuthType are those of the profile: at the sign-in, before each step and before every write.

Every other guard is unchanged (dry run before each write, maxWrites, created-object registry, reference checks). `LiveRestore` and `LiveRollback` alone stay refused with a certificate. The evidence goes to `LiveValidation-AppOnly`, and `campaign.json` records `tenantProfile`, `authMode` and `authType`: both sign-in modes count as evidence for a level when the campaign covers every operation that applies to the type; an operation that was not run, or that was refused, is not validated. A run never changes a level by itself.

Known limit: keep a campaign under 24 hours. An application token lasts about 24 hours; its automatic renewal is not validated.
