# SmartM365 Inventory Orchestrator

Product page: [Smart Inventory Orchestrator](https://workplacecloudhub.com/tools/smart-inventory-orchestrator/)

`SmartM365-Inventory-Orchestrator.ps1` (v1.5.66) is a PowerShell 7 resident scheduler that runs the SmartInventory scripts (ActiveDirectoryInventory, ExchangeInventory, M365Inventory, IntuneInventory, ...) unattended.

## Demo mode

Double-click `Start-SmartM365-Inventory-Orchestrator-Demo.cmd` in this folder to open
the normal WPF interface with fictional Contoso servers, jobs, dependencies, requests
and seven days of history. Planning includes every job from the shipped neutral
`Orchestrator-Jobs.json.template`, including disabled jobs, with the catalog's names,
arguments, schedules, groups and dependencies. Servers and execution results remain
fictional. No runtime job manifest is loaded. No tenant profile, authentication, administrator rights,
shared Orchestrator folder or resident process is needed. PowerShell 7 and WPF are
still required. The demo does not import operational management modules or load,
create, synchronize or publish runtime configuration.

All tabs remain available. Draft edits, publication, rebalance, maintenance, run/stop
requests, cancellation and rollback are simulated in memory. Auto-refresh is disabled
and the sample clock is fixed at `2026-10-18 09:30`. Closing the window discards edits.
HTML and CSV exports contain only the filtered sample history and are written to a
new per-launch folder under `%TEMP%\SmartM365-Demo\InventoryOrchestrator`. The exact
path appears in the status line with a portable `%TEMP%` prefix. HTML reports retain the `DEMO - Sample data` label and use
the same history columns as the normal export.

```powershell
pwsh -STA -NoProfile -ExecutionPolicy Bypass -File .\SmartM365-Inventory-Orchestrator-GUI.ps1 -Demo -DemoScenario Issues -DemoView Operations
```

Scenes: `Overview` (default), `Issues`, `Maintenance`, `Healthy` (since GUI 1.6.7: no failed
run, stale job, incident or log error; the Dashboard has nothing to review). Initial views: `Dashboard`,
`Operations`, `Planning`, `History`, `Requests` (opens `Operations` > `Requests`), `Servers and versions` (opens `Configuration` > `Servers and versions` since GUI 1.6.13; the `Activity` tab was removed, its lines stay in the GUI log),
`Events` (fictional log events; no resident log is read in demo mode), `Configuration`
(fictional Contoso files built from the shipped templates; no runtime configuration is read).
Use `-DemoWindowWidth` (default 1500) and `-DemoWindowHeight` (default 900) for captures.
Copy `Orchestrator-Jobs.json.template`, the local demo helper, `SmartM365.Orchestrator.ConfigView.Functions.ps1`, splash and branding assets
with the GUI for portable use. A missing catalog produces an explicit startup error.
Normal launch, `-ValidateOnly` and `-SmokeTest` retain their operational contracts.

`-Demo -ValidateOnly` builds the sample WPF window without showing it or its splash
and returns its model for offline validation. Run the targeted suite from the root:

```powershell
pwsh -STA -NoProfile -ExecutionPolicy Bypass -File .\SmartM365\Tests\Test-SmartM365GuiDemoOffline.ps1 -Application Orchestrator
```

## Pipeline request queue

Orchestrator **1.5.66**, Pipeline CLI **1.2.2** and GUI **1.6.5** queue a new
`Request run` (GUI), `-Collect` (CLI) or `Full collect` instead of refusing it while
another request is active. The queue is first in, first out: the residents process only
the oldest active request and start the next one when it is terminal. A queued request
shows `Queued` with its position in `Operations` > `Requests` and can be cancelled like
an active one.

- Queueing is accepted only when every expected resident advertises
  `PipelineQueueProtocol = 1` in its heartbeat. Otherwise the previous refusal
  (`An active pipeline request already exists`) is kept with the reason, so an older
  resident never handles a queued request.
- When a request reaches the head of the queue, the first resident records
  `ActivatedAtUtc` in its `request.json`. Dependency and launch-prerequisite wait
  timeouts count from that time, not from the time spent in the queue. The dashboard
  stale-request alert also uses it.
- A request with exactly the same jobs as a running or queued request is refused, and at
  most five requests can be active or queued (`-MaxActiveRequests` on
  `New-SmartM365OrchestratorPipelineRequest`).
- The order follows `CreatedAtUtc`. A new request is never dated before an existing one,
  even if the submitting computer's clock is behind.
- A queued request is validated against the manifest when it starts: if the published
  jobs manifest changed in the meantime, its jobs are `Rejected` as before.

## Cancel remaining pipeline jobs

### Cancel pending work and resume future schedules

In **Operations > Live**, enter a reason and select **Cancel pending work**. The preview lists the current pending jobs, active requests, catch-up windows and running jobs. On confirmation the GUI temporarily enables a reset-specific maintenance pause, which blocks scheduled, pipeline and forced launches, waits for every expected resident to acknowledge it, cancels the active pipeline requests, records the previous maintenance control in an audit receipt and resumes without the pending catch-up windows. Running collectors are never stopped. Future schedules continue after the resume cutoff; new requests submitted after the cancellation snapshot are outside its preview. All expected residents must be online, persist state successfully and advertise maintenance reset and pipeline cancellation protocols. If a step fails after maintenance was enabled, the GUI reports that the actual maintenance state must be checked before resuming; already published cancellations remain effective.

### Recover jobs

In **Operations > Live**, select **Recover jobs** and choose the selected jobs or all blocked jobs. The latter includes pending work and the latest dependency or prerequisite blocks found in the last eight days of readable history. The preview includes enabled dependencies, running jobs and jobs without an elected owner. Confirming creates an auditable request in **Operations > Requests**; a job without an eligible owner waits, and recovery dependency waits have no fixed timeout. Existing capability, concurrency, dependency and retry checks still apply.

All expected residents must be online and advertise recovery guard protocol 2 and the maintenance reset protocol; update the GUI, modules and all resident orchestrators together. Submission requires the published jobs configuration to match the preview and the preview to be less than 15 minutes old. Under the shared launch gate, running jobs, pending retries, active leases and jobs that completed since the preview are excluded. If another requested job depends on excluded work, submission is refused: let it finish, refresh and retry. Overlapping active requests are refused, and automatic orchestrator launches are fenced while the recovery request reserves the job. Direct launches outside the orchestrator are not fenced.

Immediately before starting a recovery child, the owner writes a durable shared schedule receipt under the launch gate. All owners use it to suppress the old scheduled occurrence, even after an unsuccessful attempt or ownership change; retries retain the original cutoff and future schedules remain eligible. The receipt is admission evidence, not a successful result, and does not satisfy dependencies. If the receipt cannot be written or read, the affected launch is refused. A crash between recording the receipt and starting the child can conservatively suppress an occurrence that never started; check request history and explicitly recover it if necessary.

Orchestrator **1.5.41**, Pipeline CLI **1.2.0** and GUI **1.3.2** support cooperative
cancellation. In **Requests**, select an active batch, enter a reason and choose
**Cancel remaining jobs**. Confirm the batch before publication. This is independent
of scheduling maintenance and does not publish the GUI configuration draft.

GUI **1.3.2** also provides **Cancel All remaining Jobs**, with a single reason and
confirmation listing every active pipeline batch. It includes active requests outside
the displayed recent history, not future requests, automatic schedules or running
collector processes. Each batch is validated before confirmation and revalidated
under the shared locks before cancellation. If a batch changes or a control becomes
unavailable during publication, the operation stops and reports the error; already
published cancellations remain audited. Selecting zero, one or several job rows no
longer unwraps a singleton into an invalid WPF ItemsSource.

The selected-request and all-request cancellation paths run shared-folder reads,
readiness checks, publication, persistent cancellation logs and the final Requests
refresh in an in-process background runspace (no ThreadJob module required). WPF
only applies results and displays the confirmation. A stage/elapsed-time label stays
visible before and after confirmation; slow storage still takes time but does not
block the window. Duplicate clicks and competing GUI control operations are disabled,
and automatic refresh is deferred until cancellation finishes. New batches submitted
after confirmation are not included. Partial publication and display-refresh errors
are reported separately; published cancellations are never rolled back. Closing the
GUI is refused while the operation is active: no worker, lock or collector is forcibly
stopped to impose an artificial GUI timeout. Other ordinary GUI refreshes are unchanged.

Alternatively, use the CLI against the **live shared Orchestrator folder**, never its
SharePoint/OneDrive mirror. Replace the generic paths and batch identifier below:

```powershell
$parameters = @{
    Tenant = 'test'
    SharedDataFolderPath = '<live-shared-Orchestrator-folder>'
    JobsManifestPath = '<live-shared-Orchestrator-folder>/Config/Orchestrator-Jobs.json.txt'
    Cancel = $true
    BatchId = '<active-batch-id>'
    Reason = 'Replace remaining pipeline work with controlled direct launches'
}
./SmartM365-Inventory-Pipeline.ps1 @parameters -ValidateOnly
# Only after successful read-only validation:
./SmartM365-Inventory-Pipeline.ps1 @parameters
```

- Every published expected resident must advertise cancellation protocol 1 in a fresh,
  Running heartbeat for the same tenant. Deploy the entire lot and let residents recycle
  safely; cancellation is refused during partial upgrades, startup or stale heartbeats.
  Readiness diagnostics distinguish an unsupported protocol, startup/recycling, stale
  or future heartbeat and a tenant mismatch. Do not restart a live collector to bypass
  this guard. A synchronized heartbeat copy is not proof of live control readiness.
- Since GUI 1.6.8 and Pipeline CLI 1.2.3 (shared Pipeline module), an **offline** resident (heartbeat
  older than `PeerHeartbeatStaleMinutes`) no longer blocks cancellation when its last
  heartbeat advertises cancellation protocol 1 for the same tenant: it launches nothing while
  offline, and when it returns its launch guard and pipeline retries read the published
  cancellation before any launch. The GUI confirmation and the CLI list these offline servers.
  A live resident that is starting, recycling or on an older version is still refused.
- Pending jobs and scheduled pipeline retries become `Cancelled`. Already reserved or
  running jobs continue under ordinary supervision and record their real result. No
  collector process is killed; an already running collector is not cancelled remotely.
- A shared launch fence serializes reservation/process admission and cancellation.
  Cached queues cannot resurrect a cancelled job. Running failures do not start another
  pipeline retry after cancellation. Automatic schedules are not cancelled: keep
  scheduling maintenance enabled if you intend to run collectors directly.
- Successful/failed existing results, native CSVs, logs, leases and source receipts are
  preserved. The request itself records UTC time, actor, workstation and reason. Repeating
  cancellation resumes a partially completed publication without rewriting its audit.
- A batch remains `Cancelling` while a started job has not finished. It becomes `Cancelled`
  after completion, or `Failed` if there is a genuine failure (counts retain both failures
  and cancellations). New requests remain blocked while any job is nonterminal.
- The cancellation CLI returns 0 when the control operation succeeds, not as evidence of
  a successful collection. A waiting `-Collect` console exits 3 for a cancelled batch.
  Closing that console with Ctrl+C only stops waiting; it does not cancel shared work.

Control/job locks are excluded from the SharePoint mirror. Never remove a live lock or
edit/delete a request to bypass cancellation. An inaccessible control fails closed; a
crash-held lock needs operator diagnosis before recovery, not automatic deletion.

Offline checks (synthetic data only; real SMB/deployment qualification remains separate):

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365OrchestratorPipelineCancellation.ps1
pwsh -NoProfile -Sta -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365OrchestratorGuiRequestsOffline.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365OrchestratorPipeline.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365OrchestratorMaintenanceOffline.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/SmartInventory/Orchestrator/SmartM365-Inventory-Orchestrator-GUI.ps1 -ValidateOnly
```

## Shared scheduling maintenance

Orchestrator 1.5.39 and GUI 1.2.0 add tenant-wide scheduling maintenance. In **Operations**,
enter a reason and select **Enable maintenance**; use **Disable maintenance** to resume.
Both actions require confirmation and optimistic revision checks. They publish only the
maintenance transition, never the jobs/cluster draft edited elsewhere in the GUI.

The authoritative state is `Config/Orchestrator-Maintenance.json.txt` under the shared
Orchestrator folder. GUI and residents must use that same live shared folder, not a
SharePoint/OneDrive mirror. SharePoint remains an operational mirror, not a control plane.
The state survives restart and has no automatic expiry. A persistent `.guard` coordinates
transition writes with process creation and detects disappearance of initialized state;
it is excluded from synchronization with other locks. Never delete the state or guard to
resume scheduling. Transitions are recorded in `Audit/Orchestrator_Maintenance.csv` without
creating configuration snapshots or modifying manifest hashes.

| Operation | Maintenance behavior |
| --- | --- |
| Running collector | Continues; timeout, completion, leases and logs remain supervised. |
| Automatic due launch / scheduled retry | Suspended; no new process. |
| New/pending Pipeline request and its retries | Allowed, preserving dependencies, ownership, claims and concurrency. |
| Explicit `-Force` | Still explicit; original ownership/overlap checks and dependency-bypass semantics are unchanged. Prefer Pipeline. |
| Heartbeat, peer health, mail, retention, SharePoint mirror | Continue; deliberately suspended schedules are not missing-start incidents. |
| Direct collector outside the orchestrator | Launch is not controlled; shared mail restrictions still apply. |

A pending manual request may supersede a suspended scheduled retry for the same job;
the original failure stays in run history. Maintenance never changes CSV schemas, invents
successful source receipts, weakens freshness checks, or changes prepared evidence contracts.
A manual child may still wait for an external dependency whose latest scheduled occurrence
was suspended: collect that dependency explicitly (or resume planning), rather than reuse
an inadmissible old export.

On resume, the GUI asks **Yes**, **No** or **Cancel**. Yes records a durable catch-up window
  and queues every missed occurrence of jobs enabled at confirmation, using their published
  schedule at that moment, including jobs whose
usual `MissedRunPolicy` is `Skip`. No advances scheduling cursors past suspended occurrences;
Cancel keeps maintenance active. All catch-up launches retain ownership, dependency, overlap,
  claim and concurrency checks. They are processed in scheduled order per job; independent
  jobs can run in parallel across servers. A new maintenance interval preserves unfinished
  confirmed catch-up work, even when No is chosen for the new interval. Catch-up can take a
  long time after extended maintenance. A fresh heartbeat from every expected server must
advertise catch-up support before Yes can be published. Pending automatic retries from
before resume are discarded; original failures and running process records are preserved.
The choice and per-server catch-up progress survive resident restarts; shared occurrence
  claims prevent duplicate elected launches after ownership changes. Scheduling cursors
  are not success evidence, and no run is recorded as successful merely because
  maintenance ended. Catch-up replays launch times against current source data; it cannot
  recreate the inventory as it existed at the missed time. A maintenance interval already
  resumed under an older version cannot be
replayed automatically; use explicit Pipeline requests for those jobs.

Activation requires **every published expected server** to have a fresh, Running heartbeat,
maintenance protocol 1, healthy control and acknowledgement of the current revision.
Update all residents before using the feature. The GUI shows **Applied**, **Pending**,
**Offline**, **Unsupported version** or **Control unavailable** and keeps an always-visible
banner; publication is not announced as globally applied until every acknowledgement is
present. Disabling remains possible if a server went offline, but its acknowledgement is
still pending. Since GUI 1.6.8, activation is also possible while a server is offline when
its last heartbeat advertises maintenance protocol 1 (status **Offline (applies on
return)**) and at least one server is online and applied: an offline server launches
nothing, and when it returns every launch reads the published control through the
maintenance gate. Resuming with catch-up still requires every acknowledgement. A missing, malformed or unreadable initialized control pauses new launches
(including manual ones) without abandoning job supervision. The launch-phase read and
shared gate protect activation during a scheduler tick; failure does not bypass the gate.

Offline validation (synthetic temporary data only):

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365OrchestratorMaintenanceOffline.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/SmartInventory/Orchestrator/SmartM365-Inventory-Orchestrator-GUI.ps1 -ValidateOnly
```

These tests do not qualify production SMB atomicity, real deployment, task recycling or
live multi-server operation. Deployment and a controlled production test remain separate
approval steps.

### Maintenance mail policy (1.5.40)

Deploy Core 1.0.68, Windows PowerShell 5 compatibility 1.0.49 and orchestrator 1.5.40
together. Shared Graph and SMTP helpers read live maintenance control immediately before
transport. While active, report recipients come only from the effective tenant/global
`To`, and error recipients from its `ErrorMailTo`; Cc and Bcc are removed. These are the
same values obtained by inheriting `__USE_GLOBAL__`, not literal recipient strings.
Script-local configuration is not rewritten. Normal routing returns when control is inactive.
Explicit `-MailPurpose Error` is authoritative; legacy calls also recognize an explicit
ErrorMailTo recipient or the collector's Boolean terminal `ScriptFailed` marker. Ambiguous
legacy calls without error evidence use global `To`, never script-local recipients.

Residents propagate the live shared path to their children. Direct scripts use
`OrchestratorSharedDataFolderPath` from effective global/tenant configuration, or default
to `DataAllRootPath/Orchestrator`. For a custom shared control location, configure that key
for direct launches too. Do not use a synchronized mirror as control. Missing, malformed
or inaccessible initialized control blocks sending, including SMTP fallback; a standalone
deployment with an accessible data parent and no control/cluster/guard remains inactive.

An enable/disable transition, from either the GUI or management API, is notified by a
resident using global `To` even after disable. Subject/body include the action, revision,
UTC timestamp, actor, server and reason. The existing published transition audit supplies
pending events; a single `Config/Orchestrator-Maintenance-Mail.json.txt` delivery cursor and
separate `.guard` serialize workers without holding the scheduling/GUI gate during mail.
No-op control changes do not send mail. A failed notification leaves control unchanged and
is retried after 60 seconds. First deployment initializes at the current revision without
replaying old audit mail. No resident running means notification waits for a resident.

The cursor prevents normal cross-server/restart duplicates, but an accepted mail followed
by a crash before checkpoint persistence can be resent; transport does not offer exactly-once
delivery. Revision gaps stop notification rather than silently skipping transitions.
Already running collectors with an old module keep the old code until their next process;
deploy/recycle all residents and let existing collectors finish before live qualification.

Additional offline checks (both use synthetic data and mocked transport only):

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365MaintenanceMailOffline.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365MaintenanceMailOffline.ps1
```

Version 1.5.20 mirrors the shared `Config`, `Audit`, `Election` and `PipelineRuns` operational trees to SharePoint when uploads are enabled. It creates missing SharePoint folders, preserves the `DATA-ALL\Orchestrator` hierarchy, skips locks and temporary files, uploads only changed JSON/CSV artifacts under a cluster-wide mirror lock, and removes expired mirrored concurrency leases without treating SharePoint as an operational source. GUI v1.0.6 replaces the free-text weekly-day field with Monday-to-Sunday checkboxes, disables and clears them for `Daily`, and requires at least one selected day for `Weekly`. Version 1.5.19 adds an atomic, cluster-wide `Rebalance now` request from the GUI. A resident orchestrator consumes each unique request under the planner lock, recalculates elected owners without sticky ownership, and records the applied request in the shared plan. Version 1.5.18 treats `CompletedWithWarnings` as a terminal distributed occurrence result, preserves Teams capability-probe diagnostics when cleanup is unavailable, and retries transient pipeline status-file replacement failures. Version 1.5.17 ensures that collectors requiring explicit external-action opt-in receive `-EnableConfiguredExternalActions`, including an additive migration of existing central manifests that preserves operator arguments and scheduling overrides. Version 1.5.15 standardized every orchestrator mail subject as `[SMART 365] - [tenant] - [ Orchestrator] - ...` and guaranteed that the common mail footer identifies the script and its version. Version 1.5.14 added an atomic distributed pipeline request consumed by the existing
resident orchestrators. A `Full` request selects every enabled non-manual job from
the effective shared manifest, includes dependency closure, preserves election,
claims, locks, dependencies and concurrency, and reports one shared batch status.

It is started by a single Windows Task Scheduler task (at server startup plus a daily trigger), loops with a one-minute tick, launches each job exactly at its scheduled occurrences, and exits cleanly after a configurable maximum lifetime (default 24 hours) so Task Scheduler restarts a fresh instance (memory recycling). The orchestrator recycle never interrupts a running job (see "Detached jobs and re-adoption").

## Files

| File | Purpose |
| --- | --- |
| `SmartM365-Inventory-Orchestrator.ps1` | Orchestrator script (PowerShell 7). |
| `SmartM365.Orchestrator.Distributed.psm1` | Automatic capability probes, weighted election planner and atomic occurrence claims. |
| `SmartM365.Orchestrator.Management.psm1` | Shared configuration validation, atomic publication, versions, rollback, audit and multi-server history aggregation. |
| `SmartM365.Orchestrator.Maintenance.psm1` | Shared scheduling state, revision-checked transitions, server acknowledgements and launch gate. |
| `SmartM365.Orchestrator.Pipeline.psm1` | Full/group selection plus atomic shared pipeline request and per-job batch status management. |
| `SmartM365-Inventory-Pipeline.ps1` | Read-only pipeline validation or atomic `-Collect` submission, with wait-by-default aggregation. |
| `SmartM365.Orchestrator.Insights.psm1` | Read-only GUI data layer: live operations, job health, dependency readiness, recent pipeline requests, job run requests and resident log events. Testable headless. |
| `SmartM365.Orchestrator.ConfigView.psm1` and `SmartM365.Orchestrator.ConfigView.Functions.ps1` | Read-only data layer of the GUI `Configuration` tab: reads the global, tenant and mail configuration through the JsonTransport names while respecting the transport lock, compares them with their templates, resolves effective values and masks sensitive values. The pure helpers are dot-sourced by the demo. |
| `SmartM365.Orchestrator.ReportCadence.psm1` | Discovers supported scripts and saves their report mail cadence through JsonTransport. |
| `..\..\Config\SmartM365.ConfigDescriptions.json` | Versioned short English description of every key of the three configuration templates (with `*` patterns for repeated keys such as `Scripts.*.From`) and the list of sensitive key patterns hidden by the `Configuration` tab. |
| `SmartM365-Inventory-Orchestrator-GUI.ps1` | Central WPF console for live operations, planning, dependencies, run requests, server assignment, election visibility, history and configuration versions. |
| `Set-SmartM365-OrchestratorTimeoutPolicy.ps1` | Preview-first migration that applies 23-hour daily-once and 6-day weekly-once timeouts to the shared configuration (except the intentional exceptions returned by `Get-SmartM365OrchestratorTimeoutPolicyExceptions`), then publishes through the normal versioned/audited path with `-Execute`. |
| `Set-SmartM365-OrchestratorSchedulePlan.ps1` | Preview-first publication of the template planning fields (schedule, timeout, dependencies, concurrency key, dependency rule) into the shared configuration; removes `Exchange2016-Local-Mailboxes-Fast`; keeps arguments, Enabled flags (unless `-SyncEnabled` takes them from the template) and every other operational field; publishes through the versioned/audited path with `-Execute`. |
| `SmartM365-Inventory-Orchestrator.local.json.template` | Safe committed template; copied to `SmartM365-Inventory-Orchestrator.local.json` at first run (the runtime `.local.json` is Git-ignored). |
| `Orchestrator-Jobs.json.template` | Safe committed jobs-manifest template (all schedules, neutral `AllowedServers`). |
| `Orchestrator-Cluster.json.template` | Safe committed cluster template. The shared runtime file is bootstrapped from the first server's current local cluster settings. |
| `Orchestrator-Jobs.json` | Legacy/local bootstrap manifest, Git-ignored. With central configuration enabled, its current values seed the shared manifest only when the shared manifest does not exist yet. |
| `Install-SmartM365-Inventory-OrchestratorScheduledTask.ps1` | Installs or removes the unattended Windows scheduled task under a dedicated service account. |
| `..\..\..\Install-WorkplaceCloudHub-CodeSigningCertificate.ps1` | Installs the committed public Authenticode certificate into `LocalMachine` trust stores by default; `CurrentUser` remains available explicitly. |
| `SmartM365.Inventory.Launch.psm1` | Launch engine (Windows PowerShell 5.1 and PowerShell 7): reads the catalog, resolves tenant, runtime and execution mode, prepares the local cache and runs the job or manual entry. The orchestrator uses it for every job whose catalog definition declares `Runtime` or `Execution`. |
| `Invoke-SmartM365InventoryJob.ps1` | Command-line entry of the engine, started by `..\SmartInventory.cmd` (`-List`, `<Name> [-Now]`, `<Job> -Request`, `-WhatIf`, `-ExecutionMode`). |
| `..\SmartInventory.cmd Orchestrator-ScheduledTask-Installer` | Guided elevated scheduled-task installation or removal (Windows PowerShell 5.1). Also creates or removes the Start menu shortcut of the GUI. |
| `..\SmartInventory.cmd Orchestrator-Start` | Starts a resident orchestrator in the console (`-Connect`). GUI: `Operations` > `Start`. |
| `..\SmartInventory.cmd Orchestrator-FullCollect` | Submits the `Full` pipeline and waits for its shared completion status. GUI: `Operations` > `Full collect`. |
| `..\SmartInventory.cmd Orchestrator-GUI` | Opens the WPF management console (PowerShell 7, STA). The installer also creates a Start menu shortcut without a console window. |
| `..\SmartInventory.cmd Orchestrator-SendSummary` | Sends the all-server execution-summary email with a consolidated row per job plus separate detailed tables for the last 24 hours and 7 days. GUI: `Operations` > `Send summary`. |

| `..\SmartInventory.cmd Orchestrator-Stop` | Requests a clean stop for the running orchestrator instance of this computer. GUI: `Operations` > `Stop`. |

| `Restart-SmartM365-Inventory-Orchestrator.ps1` | Stops the orchestrator cleanly, then starts the existing scheduled task. |
| `..\SmartInventory.cmd Orchestrator-Restart` | Clean restart of the scheduled task. GUI: `Operations` > `Restart`. |

The former `..\Launchers\Orchestrator\*.cmd` names remain for one version as one-line aliases of `SmartInventory.cmd` (see the SmartInventory README); the tenant comes from `-Tenant`, then `SMARTM365_ORCHESTRATOR_TENANT`, then `DefaultTenant` of `SmartM365.global.local.json`, where the old launchers always passed `prod`.


Runtime files are tenant-isolated, created automatically and Git-ignored. State, job-run CSVs and logs use a per-server suffix (for example `{{DataAllRootPath}}\Orchestrator\SRV01`) to prevent collisions. The lifecycle CSV stays one level above the server folders so it provides a single tenant-wide history across all orchestrator servers:

| File | Location | Purpose |
| --- | --- | --- |
| `Config\Orchestrator-Jobs.json` | `{{DataAllRootPath}}\Orchestrator` | Shared operational job configuration. All servers hot reload it. |
| `Config\Orchestrator-Cluster.json` | `{{DataAllRootPath}}\Orchestrator` | Shared expected-server list, server states (Active/Inactive), election weights, server policies and peer-monitoring settings. |
| `Config\Versions\<VersionId>` | `{{DataAllRootPath}}\Orchestrator` | Immutable before/after snapshots created for every publication and rollback. |
| `Audit\Orchestrator_ConfigChanges.csv` | `{{DataAllRootPath}}\Orchestrator` | User, source server, timestamp, hashes, version ID and change summary for every publication. |
| `SmartM365-Orchestrator-GUI\<Server>\SmartM365-Orchestrator-GUI_<yyyyMMdd>.log` | `{{LogAllRootPath}}` | Persistent GUI activity and technical error details. A local `%LOCALAPPDATA%\SmartM365\Logs` fallback is used only when the central log root is unavailable. |
| `Orchestrator_Runs.csv` | `{{DataAllRootPath}}\Orchestrator` | Tenant-wide lifecycle history: one row per orchestrator process, shared across servers and retained indefinitely. |
| `Orchestrator_Runs.lock` | `{{DataAllRootPath}}\Orchestrator` | Cross-process file lock serializing lifecycle CSV updates from all servers. |
| `Orchestrator-State.json` | `{{DataAllRootPath}}\Orchestrator\<Server>` | Per-job state (last occurrence, last run, running PID). Atomic writes. |
| `Orchestrator-Heartbeat.json` | `{{DataAllRootPath}}\Orchestrator\<Server>` | Rewritten at every tick: timestamp, PID, running/pending jobs, ready capabilities and active election plan. |
| `Orchestrator-Capabilities.json` | `{{DataAllRootPath}}\Orchestrator\<Server>` | Generated automatically at startup and periodically; contains only readiness evidence and Graph application role names, never tokens or secrets. |
| `Orchestrator-ElectionPlan.json` | `{{DataAllRootPath}}\Orchestrator\Election` | Shared weighted assignment plan generated under an atomic planner lock. |
| `Orchestrator-RebalanceRequest.json` | `{{DataAllRootPath}}\Orchestrator\Election` | Latest atomic GUI rebalance request. The shared plan records its `RequestId` after application, making the request idempotent across resident servers. |
| `<Job>\<Occurrence>.json` | `{{DataAllRootPath}}\Orchestrator\Election\Claims` | Atomic cross-server occurrence claim. Prevents duplicate launches and records owner/status through retries and restarts. |
| `<ConcurrencyKey>.json` | `{{DataAllRootPath}}\Orchestrator\Election\Concurrency` | Atomic cluster-wide lease. Serializes jobs sharing a `ConcurrencyKey`, including jobs elected on different servers. |
| `<BatchId>\...` (archived requests) | `{{DataAllRootPath}}\Orchestrator\PipelineRuns-Archive` | Pipeline requests ended more than `PipelineRunArchiveDays` ago, moved there by the residents and purged after `PipelineRunArchiveRetentionDays`. Listed by the GUI history, not mirrored to SharePoint. |
| `<BatchId>\request.json` and `Jobs\<JobName>.json` | `{{DataAllRootPath}}\Orchestrator\PipelineRuns` | Immutable pipeline request plus atomically updated per-job statuses shared by all resident servers. |
| `Orchestrator-StopRequested.json` | `{{DataAllRootPath}}\Orchestrator\<Server>` | Temporary manual stop request written by `-Stop`; consumed and removed by the resident instance. |
| `Orchestrator.lock` | `{{DataAllRootPath}}\Orchestrator\<Server>` | Global lock; prevents two instances for the same tenant. Stale locks (dead PID) are recovered with a warning. |
| `Orchestrator_JobRuns_<yyyyMMdd>.csv` | `{{DataAllRootPath}}\Orchestrator\<Server>\JobRuns` | Daily job-run tracking CSV (atomic writes). |
| `SmartM365-Inventory-Orchestrator_<Server>_<yyyyMMdd>.log` | `{{LogAllRootPath}}\SmartM365-Orchestrator\<Server>` | Orchestrator log, daily rotation. |
| `Job-<JobName>_<Server>_<timestamp>.log` | `{{LogAllRootPath}}\SmartM365-Orchestrator\<Server>\Jobs` | One log per job execution (stdout + stderr of the child process). Legacy files from old per-job subfolders such as `Jobs\AD-HealthCheck` are migrated into this flat `Jobs` folder on startup when they are not referenced by a running job. |

Because tenant contexts resolve separate data roots, `prod` and `test` lifecycle histories remain isolated. For `AssignmentMode = "Elected"`, all servers read one shared plan and an occurrence can be claimed atomically by only one owner. Empty `AllowedServers` therefore no longer means that every server launches an elected job; the legacy behavior remains only for old manifest entries without `AssignmentMode`.

When SharePoint upload is enabled, one resident server at a time mirrors `Config`, `Audit`, `Election` and `PipelineRuns` beneath the corresponding SharePoint `DATA-ALL\Orchestrator` path at `OrchestratorSharePointUploadIntervalMinutes`. Only JSON and CSV files are managed; `.lock`, `.tmp`, `.guard` and takeover-lock files are excluded. SharePoint is a read-only operational copy for administrators and is never read back by the scheduler. Durable configuration and audit history is not deleted remotely (claims and pipeline requests follow their retention below). A mirrored `Election\Concurrency` lease is removed after its local lease disappears so SharePoint does not show an expired active lock. Since 1.5.74, the remote copy of a pipeline request moved to the local `PipelineRuns-Archive` folder is removed as well (that folder is not mirrored); a request folder that disappears without being archived keeps its remote copy.

### Central management GUI

Open the Start menu shortcut `WorkplaceCloudHub\SmartM365 Orchestrator - <Tenant>` created by the scheduled-task installer, or run `..\SmartInventory.cmd Orchestrator-GUI`. The GUI:

- opens on a `Dashboard` (GUI 1.4.0) that answers "is everything fine, and if not where to look": a coloured status banner (green, orange or red) summarizing online servers, running and pending jobs, failures in 24 hours and maintenance; nine clickable tiles (`Jobs`, `Enabled`, `Servers online`, `Running`, `Pending` with the main wait reason, `Job health` = failing/stale/no recent success, `Failures 24 h`, `Log errors 24 h` from the resident logs, lowest application `Certificate` validity from the heartbeats) that open the related tab or filter; a `To review` list sorted by severity (stale or missing heartbeats, paused state persistence, launch-prerequisite blocks, certificates under 30 days, maintenance on or unavailable, failing/stale jobs, unassigned election groups, peer incidents, pipeline requests active for more than 6 hours, heartbeat/state-persistence/configuration-reload log lines in the last hour, ignored once that resident has restarted after the last such line), where a double-click opens the related view; an enriched server grid (state, version, running/pending, recycle, elected jobs, certificate, state persistence, ready capabilities); and a `Next 24 hours` timeline with one lane per server showing each scheduled occurrence on its elected (or pinned) owner with its average duration, running jobs in dark blue, groups without owner in orange and occurrences suspended by maintenance in grey. The dashboard is built read-only by the background refresh worker, at startup, when the tab is opened, on `Refresh` and on each 60-second auto-refresh while it is visible; a failure is shown in the banner without hiding the other views. When a requested build lasts more than 350 ms, a non-modal `Loading dashboard...` overlay with the current step covers only the Dashboard tab (the rest of the window stays usable); the periodic auto-refresh updates in place without the overlay. Offline check: `pwsh -NoProfile -STA -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365OrchestratorGuiDashboardOffline.ps1`;
- runs operations from the `Operations` tab (GUI 1.5.0): the buttons `Start`, `Stop`, `Restart`, `Full collect` and `Send summary` run the same commands as the former `Launchers\Orchestrator` files, with the GUI tenant, in a new console after a confirmation; the `Jobs` sub-tab lists the catalog jobs with their script version, runtime, effective execution mode and its source, previews the resolved command, runs a job now on this computer (`Run now`, like `SmartInventory.cmd <Job>`) or through the orchestrators (`Request`, with or without its dependencies; GUI 1.6.12 adds a header button next to `Publish changes`, labelled `Refresh Power BI data` since GUI 1.6.25, that requests `WorkplaceEvidence-Prepare` alone, without its dependencies, enabled when it is in the published configuration; since GUI 1.6.25 `Apply to draft` confirms with a popup that the change stays in the draft until `Publish changes`; `Send summary` runs hidden behind a wait window and reports whether the email was sent), and sets the execution mode of the on-premises jobs in the draft (`(default)`, `LocalCache`, `Direct`, `Auto`; one job or all of them, applied by `Publish changes`); the `Manual launches` sub-tab lists the manual entries (except those marked `HideInGui`) with their resolved command and asks for a confirmation before an entry that modifies data (the console then asks for `WRITE`). Previews use the published configuration. Since GUI 1.6.21 `Running jobs` and `Pending jobs` are stacked at full width, `Running jobs` shows `Est. remaining` (`~N min`, or `over by N min` once the run exceeds its estimate) and `Pending jobs` shows `Est. duration (min)`; the estimate is the average successful duration of the recent runs (job health, as in the Dashboard timeline), else the catalog `EstimatedDurationMinutes`, and its source is in the tooltip. Since GUI 1.6.25 `Running jobs` also shows `Est. end` (start time plus the estimate, `overdue since <date>` once passed), and every GUI popup uses the branded dialog (navy header, coloured icon, selectable text, same OK/Yes/No/Cancel answers). `Live` shows, per server: heartbeat state (`Online`, `Starting`, `Recycling`, `Stale`), heartbeat age, version, running jobs with their duration, pending jobs with the orchestrator reason (dependency, `ConcurrencyKey`, peer claim), and time until the planned recycle (GUI 1.6.17 moved the active peer-monitoring incidents and the orchestrator mails of the last 24 hours to the bottom of the `Events` tab, where a double-click still opens the mail copy, so the running and pending job grids use the freed height);
- shows enabled jobs, next occurrences, current elected owners and server health, plus per-job health columns computed from 21 days of all-server runs: `Health` (`OK`, `Stale`, `Failing`, `NoRecentSuccess`, `Disabled`, `Manual`), last status, last success, its age, the expected maximum age (longest schedule gap + 2 h + average duration, the same rule as the `FreshSuccess` gate) and the average duration;
- shows in `Planning` and `Operations` > `Jobs` (GUI 1.6.9) the last success and the **SWI validity** of each job's latest collection, with the days left before it expires. It is computed at each full refresh, read-only, with the same limits as `WorkplaceEvidence-Prepare` (`Get-SmartM365OrchestratorSwiValidity`): DATA-LAST file write time against `PreparedMaxSourceAgeHours` and `PreparedSourceAgeOverrides` (Prepare local configuration, else its template) or the `maxAgeHours` of an optional input; collector receipt start time for the native sources (48 h, DiscoveredApps 240 h with a warning after 168 h); receipt completion time for the Intune operational groups. A job's value is its most urgent required input: `Valid`, `Expires < 24 h`, `Aging (accepted)`, `Expired`, `Missing`, `Missing receipt`, `Receipt not completed`, `Incomplete group`, `Empty` or `Future timestamp` followed by `- blocks SWI` (Prepare would refuse the batch; GUI 1.6.10 shows these job rows in red and GUI 1.6.11 lists them as Critical items in the Dashboard 'To review' list, which opens Planning), the same states followed by `(optional)` when only optional inputs are affected, `Old - still used (optional)` when an optional input (or a complete Intune operational group) is older than its target, since Prepare keeps it as the latest available data, `Not collected (optional)` for an absent Intune group, or `Not used by SWI`. The tooltip names the limiting input, its rule and expiry, and other failing inputs; outputs shared by several jobs of the same script show the same value. Producer scripts come from the CMDB source registry, the Intune operational contract and a mapping in the Insights module that `Test-SmartM365OrchestratorSwiValidityOffline.ps1` keeps aligned with the SWI contracts. SWI's Data Trust score (business snapshot dates) is separate and not shown here;
- edits frequency, times, weekly days, missed-run policy, enabled state, retry/timeout values and assignment mode;
- edits `DependsOn`, `DependencyMode` (`LatestOccurrence` or `FreshSuccess`) and `DependencyMaxAgeHours` (0 = automatic; a value is a floor), shows why the selected job waits (per dependency: rule, state, last success, age, maximum age) and lists the jobs that depend on it; disabling a job used by enabled jobs asks for confirmation, and an invalid dependency (unknown job, cycle, self) leaves the draft unchanged;
- submits `Request run` for the selected job through the orchestrators (same contract as `SmartM365-Inventory-Pipeline.ps1 -Job <Job> -Collect -NoWait`, optionally with its enabled dependencies) on the published configuration, and follows requests with per-job status, owner server and detail in the `Operations` > `Requests` sub-tab (a main tab before GUI 1.6.3); since GUI 1.6.5 a request submitted while another one is active is queued (see Pipeline request queue). From GUI 1.6.2 both entries (`Planning` > `Request run` and `Operations` > `Jobs` > `Request (orchestrators)`) submit in the background after the confirmation: a small wait window (animated even when Windows animations are off) shows `Submitting request for <Job>... Please wait.`, both request buttons, `Refresh` and cancellation stay disabled and auto-refresh is skipped until the result. The result distinguishes a recorded request (BatchId, job count; no job has started yet) from a refusal (nothing recorded) and from an uncertain result (a new batch appeared or the check failed: review `Requests` before trying again). Nothing is ever resubmitted automatically and the wait window has no cancel button, because a recorded request cannot be withdrawn from it;
- shows from GUI 1.6.3 a `Version` column in `Operations` > `Jobs` and `Planning`: the `.VERSION` header of the job script present on the computer running the GUI (not necessarily the copy deployed on each orchestrator server). Only the first 8 KB of each script is read, never executed, by the background `Full` refresh (startup and `Refresh`); a cache keyed by size and last write time re-reads only changed scripts (about 40 ms for the whole catalog without cache). `missing` means the script is absent, `?` that no valid `.VERSION` was found; a read failure only leaves the column empty;
- refreshes `Operations` and `Requests` every 60 seconds while `Auto-refresh` is checked; this never reloads the configuration draft;
- shows in the `Events` tab (GUI 1.3.16) the events of the resident orchestrators of every expected server, read from their daily logs `{{LogAllRootPath}}\SmartM365-Orchestrator\<Server>\SmartM365-Inventory-Orchestrator_<Server>_<yyyyMMdd>.log` (the folder that already holds the orchestrator mail copies): every `ERROR` and `WARN` line, plus the `INFO` lines of the categories `Lifecycle` (start, `exiting normally`, runtime update candidate/validated recycle, `Recycling` heartbeat, maximum lifetime), `StopRequest` (consumed, written, orphan retired, job stop requests), `Heartbeat` (`Failed to write heartbeat`), `StatePersistence` (unavailable/recovered), `ConfigReload` (cluster or jobs reload rejected) and `Maintenance` (`Maintenance control ...`). Uncategorized lines are `Error` or `Warning`; mail, SharePoint and periodic heartbeat lines are ignored. Columns: time, server, level, category, count, first occurrence and message; the selected row shows the full message and its log file. Filters: server, level (`All`, `Errors and warnings`, `ERROR`, `WARN`, `INFO`), category, period (1 h, 6 h, 24 h default, 3 days, 7 days) and case-insensitive text; `Group repeats` (on by default) merges identical messages of one server, and at most the newest 5000 rows are displayed. The logs are read only while the tab is open, by the same background worker as the live refresh (tab opening, period change, `Read logs`, `Refresh` and the 60-second auto-refresh), so the window never blocks. Each refresh reads only the complete lines appended since the previous one, through a shared read-only handle; the tab never writes to a log, state or shared file. An unreadable log or folder is reported per server in the summary line without hiding the live operations. Offline check on synthetic logs: `pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365OrchestratorGuiEventsOffline.ps1`;
- shows in `Configuration` > `Settings` (sub-tab since GUI 1.6.13, next to `Servers and versions`, which also lists, per server, the orchestrator version, OS, CPU, RAM, drive C: size and free percentage that each orchestrator reads once at startup and publishes in its heartbeat (`SystemInfo`, orchestrator 1.5.68; column `Started at (static)` since GUI 1.6.18), never queried by the GUI; since orchestrator 1.5.71 the drive C: free percentage is also refreshed with every 5-minute sample (`ResourceUsage.SystemDriveFreePercent`, column `Usage at` = time of the latest sample; an older orchestrator keeps its startup value); a server under 10% free on C: is shown in red; since orchestrator 1.5.69 and GUI 1.6.14 each orchestrator also samples its CPU and memory use every 5 minutes into `<Server>\Orchestrator-Metrics.json`, which keeps only the last 12 hours (older samples are dropped at each write, the curve continues after a restart), and publishes the latest sample in its heartbeat (`ResourceUsage`): the `Dashboard` and `Servers and versions` show `CPU %` and `RAM %` and one 12-hour chart per server (blue = CPU, green = RAM, a stopped orchestrator leaves a gap); GUI 1.6.0; rows sorted alphabetically by parameter since 1.6.1), read-only, the configuration of the GUI's current tenant profile (`-Tenant`, never a hard-coded profile): one sub-tab per file, `Config\SmartM365.global.local.json(.txt)`, `Config\Tenants\<profile>.local.json(.txt)` and `Config\Tenants\<profile>.mail.local.json(.txt)`, each with the columns Parameter (full dotted path, for example `Scripts.SmartM365-ActiveUsers-Inventory.From`), Value, Effective value, Source, Template and Description. Tenant values that are `__USE_GLOBAL__`, `USE_GLOBAL` or blank show the value actually used and its source (`global`, `default (global template)` or `default (script)`), with the same rule as `Get-SmartM365EffectiveGlobalConfig`; mail `From`/`Cc` overrides that inherit show the tenant or global sender. Keys present in a file but absent from its template are marked `Not in template` and, since GUI 1.6.13, hidden from the grids (the status line still counts them), and template keys absent from the file are listed as `Missing from file`; entries of free maps defined as `{}` in the template (for example `AdComputerNameCountryPrefixes`) are not flagged. Descriptions come from the versioned `Config\SmartM365.ConfigDescriptions.json`. Sensitive values (patterns listed in that file: thumbprints, secrets, passwords, tokens, API keys, Teams webhook URLs, AppId and TenantId) are hidden by default; `Show` reveals them for 30 seconds, and they are hidden again when the time ends or the tab is left; the text filter never matches a hidden value and the grids do not copy to the clipboard. `Refresh` re-reads the files through the background refresh worker (also on tab opening and auto-refresh while the tab is visible) and `Open folder` opens the folder of the selected file. Nothing is written: files are located with the JsonTransport names (`.json.txt` or legacy `.json`, a divergent pair is reported, never merged), a held `.transport.lock` is waited for up to 10 seconds and then reported as busy, and the lock or journal files are never created (the migrating resolver `Resolve-SmartM365JsonConfigurationPath` is deliberately not called). No configuration value is written to the GUI log. Offline check: `pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365OrchestratorGuiConfigurationOffline.ps1`;
- edits the expected server list, election weights and operational server policies;
- filters the all-server run history by date, server, job and status (the real statuses `Success`, `CompletedWithWarnings`, `Failed`, `TimedOut`, `Interrupted`, `Retried`), with a `Failures 24 h` shortcut, CSV/HTML export and log opening (a message explains when the log is not reachable from the GUI computer);
- validates the complete jobs and cluster documents before publication;
- sorts the Planning grid by job name by default, uses Monday-to-Sunday checkboxes for `Weekly` schedules, and enables the pinned-server selector only for `Pinned` assignment, where exactly one expected server is required;
- submits `Rebalance now` as an explicit atomic request against the active published configuration; the next resident tick recalculates only `Elected` owners from live capabilities, weights, policies and duration history;
- uses an atomic cross-server lock and hash comparison to reject concurrent/stale edits;
- replaces shared JSON through a bounded Windows/SMB-compatible retry, skips unchanged files and rolls back an earlier replacement if the second configuration file fails;
- creates before/after versions and an audit row for every successful publication or rollback;
- writes timestamped activity and full technical error details to the daily GUI log under `LogAllRootPath`.

The GUI never manipulates processes directly. `Request run` writes an atomic pipeline request that the resident orchestrators execute on the elected owner with their normal claims, `ConcurrencyKey` leases and dependency rules; a request is refused when an elected job has no owner in the current plan, when the same jobs are already running or queued, or when another request is active and a resident does not support the queue; otherwise it is queued behind the active request. In Operations, select one running job, enter a reason, and choose `Stop selected job`. The GUI checks the current owner heartbeat, then writes a request tied to the server, job, PID and exact process start time. The owner verifies that identity and persists the stop intent before ending the process tree. Since orchestrator 1.5.72 this also works for a job re-adopted after an orchestrator restart (the expected process name was lost on re-adoption, so the stop was deferred as a start-time mismatch); a PID whose start time differs is still refused. The final run is `Cancelled`, is not retried automatically, and blocks dependents when `ContinueOnError` is false. The stop request remains in the owner's `JobStopRequests` folder with its final result and operator reason. It requires the owner runtime to advertise `JobStopProtocol = 1`; an older or stale resident cannot accept the request. This action is separate from `Cancel remaining jobs`, which affects pending pipeline work only. `Rebalance now` changes only the shared election plan; it does not launch a job. `Elected` ownership is displayed from the generated plan and cannot be edited directly. To choose a fixed owner, set `AssignmentMode` to `Pinned` and select exactly one expected server. `Manual` jobs remain excluded from scheduled election.

### Full and group pipeline collection

Validate the exact effective plan without creating a request or launching a collector:

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\SmartM365\SmartInventory\Orchestrator\SmartM365-Inventory-Pipeline.ps1" -Tenant prod -Pipeline Full -ValidateOnly
```

Submit the same plan to the resident orchestrators and wait for every selected job:

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\SmartM365\SmartInventory\Orchestrator\SmartM365-Inventory-Pipeline.ps1" -Tenant prod -Pipeline Full -Collect
```

To run only named jobs (script 1.1.0, orchestrator 1.5.36):

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\SmartM365\SmartInventory\Orchestrator\SmartM365-Inventory-Pipeline.ps1" -Tenant prod -Job WorkplaceEvidence-Prepare -Collect
```

`-Job` accepts one or more names (also comma-separated) and is exclusive with `-Pipeline`. Dependencies are not added unless `-IncludeDependencies` is given. For a dependency outside the request, the orchestrator applies the requested job's scheduled dependency rule (`FreshSuccess` with its maximum age, otherwise the latest scheduled occurrence of an elected dependency or the local state of a legacy one): the job waits, then ends `BlockedDependencyTimeout`, and a failed dependency ends it `BlockedDependencyFailed`. Since 1.5.67, a request job that waits shows why: its request status stays `Pending` on the evaluating server with a `Detail` that lists each blocking dependency and its reason (`outside request: Running on <server> since <time>`, `no successful run in the last <n> h`, `in request: Running on <server>`...), and the heartbeat lists it with the reason `WaitingDependencies`, so GUI `Operations` > `Live` > `Pending jobs` and `Requests` > `Jobs of the selected request` show it; a scheduled retry keeps its `RetryScheduled` status. `SmartInventory/LaunchersByOrchestrator/` contains one generated launcher per job for this mode. Since 1.5.36, disabled or manual dependencies are ignored by every pipeline selection, as by the scheduled gate, and listed as ignored; before, they made `-Pipeline Full` fail (WorkplaceEvidence-Prepare depends on the disabled Microsoft 365 Backup collectors).
Since 1.5.37, a job status left `Starting` or `Running` after its final shared write failed is reconciled by the server that wrote it, once that server no longer supervises the job: from the terminal shared claim of the request occurrence (elected jobs), otherwise from its own job-run history for that exact occurrence, or a pending retry becomes `RetryScheduled`; without any recorded result the status becomes `Interrupted` only after the job timeout plus `ElectionClaimGraceMinutes`. Before, such a status kept the batch active forever and every later request was refused with "An active pipeline request already exists".
`Full`, `AD`, `Exchange`, `ExchangeOnPrem`, `M365` and `Intune` are supported (`Exchange2016`, the former name of `ExchangeOnPrem`, is still accepted since 1.5.96). Selection is driven by the current shared manifest: disabled jobs and `AssignmentMode=Manual` jobs are excluded, while required enabled dependencies are added automatically. `-Collect` rejects a second active batch, requires a current elected owner for each elected job, and waits by default; `-NoWait` returns after the atomic request is published. Pipeline occurrences do not update `LastScheduledOccurrence`, so a manual full collection never shifts the normal schedule. Exit code `0` means success, `3` means completed with warnings, and `1` means failure, rejection or wait timeout.

`CentralConfigurationEnabled` defaults to `true`. Local `.local.json` files still own machine/runtime concerns such as tenant authentication, paths, mail transport, capability probing and concurrency. The shared files own job planning and cluster policy. Supplying the CLI `-JobsManifestPath` override disables central configuration for that invocation, which keeps isolated tests and diagnostics possible.

### Job renames (1.5.96)

The template can declare `RenamedJobs` (`{ "old name": "new name" }`) and `RenamedGroups` (`{ "old group": "new group" }`). At startup, the template synchronisation of the shared jobs manifest renames, under the configuration lock, every shared job that still has an old name when the template defines the new name and the manifest does not have it yet: the job keeps its local settings (`Enabled`, `Schedule`, `AssignmentMode`, `AllowedServers`, retries...), every `DependsOn` that names it follows, and a `Group` listed in `RenamedGroups` takes the new value. A byte copy of the manifest is written first next to it as `Orchestrator-Jobs.before-job-rename-<yyyyMMdd-HHmmss>.json.txt` (the manifest's JSON suffix is kept; up to 1.5.98 the name ended in a bare `.json`, which the SharePoint operational mirror refuses in JsonText mode), and the orchestrator log lists the renames. `SmartInventory.cmd` still resolves an old name to the renamed entry, with a warning.
Election claims, producer receipts, logs (`Job-<Name>_...`) and Insights durations stay under the old name and are not migrated, and the first occurrence after the rename is not a missed run. Since 1.5.97, at startup and on each manifest reload, each orchestrator copies in its own state the last completed run (`LastRunStart`, `LastRunEnd`, `LastStatus`, `LastExitCode`) of the old name to the new name while the new name has no run of its own; the orchestrator log lists each copy. A `FreshSuccess` dependent on a pinned renamed job is therefore ready from the last successful run under the old name. Since 1.5.98, the `FreshSuccess` gate of an elected renamed job also reads the election claims kept under its former names, so a recent success claim under the old name releases the dependent too.
1.5.96 renames the `Exchange2016` group to `ExchangeOnPrem` and its jobs from `Exchange2016-*` to `ExchangeOnPrem-*` (for example `ExchangeOnPrem-Local-Mailboxes-Inventory`); the `Launchers\Jobs\Start-*` and `LaunchersByOrchestrator\Request-*` aliases follow the new names.

### Orchestrator SharePoint uploads and dependency wait logging

When SharePoint upload is enabled in the tenant configuration, the orchestrator mirrors stable operational artifacts to the configured SharePoint target folder, preserving the local `DATA-ALL` and `LOG-ALL` relative paths. Job logs are uploaded when the child process reaches a terminal state. Mail HTML copies are uploaded immediately after successful mail send. The resident orchestrator log, state, heartbeat, lifecycle CSV and daily job-run CSV are uploaded periodically according to `OrchestratorSharePointUploadIntervalMinutes` and once more during graceful shutdown or recycle.

Since v1.5.94, all these uploads pause for 15 minutes when the Microsoft Graph token cannot be obtained. Before, a server that could not reach the Microsoft endpoints retried the token (3 attempts of 60 seconds) for each file in turn, so one periodic pass held the tick loop for 17 minutes or more. During that time the orchestrator read no stop request and its heartbeat could go stale. Now the first token failure logs one `SharePoint uploads paused` warning that names the file. Later uploads return at once until the pause ends, and the next successful token logs `SharePoint uploads resumed` with the number of skipped uploads. Files stay on the shared storage: the next periodic pass uploads the log, state, heartbeat, CSVs and mail HTML copies, and deferred artifacts stay in server state. Job logs are uploaded only when their job ends, so a job log skipped during a pause stays on the share and is not uploaded later. A failure after the token was obtained, such as a 5xx error or a SharePoint lock, affects only that file. Offline test: `Tests/Test-SmartM365OrchestratorSharePointTokenPauseOffline.ps1`.

v1.5.95 fixes a 1.5.94 bug. 1.5.94 called `Connect-SmartM365GraphForSharePointUpload` directly, but SmartM365.Core does not export that function. The first SharePoint upload therefore raised an error outside the upload `try`, and the orchestrator stopped, then restarted through the task trigger. The check now runs in the SmartM365.Core module scope, where the token it obtains is also cached for the upload that follows. If the check itself fails, the orchestrator logs one warning and the uploads run as before 1.5.94; the orchestrator never stops because of it.

The periodic operational-folder mirror compares each file's size and last-write time with the previous mirror state. Since v1.5.30, an unchanged JSON file without a legacy/preferred JSON twin is not re-read or re-parsed; changed files, twin pairs and forced mirrors are still fully validated. While the mirror runs, the shared heartbeat is refreshed at most once per minute so peers do not declare the server stale and the election does not drop its jobs.

### Occurrence claim retention

Occurrence claims under `Election\Claims` are coordination state only: duplicate-launch protection, the 8-day catch-up and dependency lookback, and peer monitoring. Run history is kept in the JobRuns and lifecycle CSV files. Since v1.5.31, once per hour and under a shared lock, the orchestrator removes claims whose scheduled occurrence (from the file name) is older than `ElectionClaimRetentionDays` (default 14; `0` disables; enabled values below 9 are raised to 9). Only terminal claims (`Success`, `CompletedWithWarnings`, `Failed`, `TimedOut`, `Interrupted`) whose `SafeUntilUtc` has passed are removed, together with the expired-claim archives and transport journal of the same occurrence; active, still-safe or unreadable claims are kept and counted in the log. The next operational mirror then deletes the matching SharePoint copies (Graph deletion to the site recycle bin). Both steps are bounded by `ElectionClaimRetentionMaxSecondsPerRun` (default 120 s) and refresh the heartbeat, so an initial backlog is drained over several hourly runs without blocking the scheduler.

Since v1.5.102, the mirror summary names the first five files that failed; a file removed by another server between the scan and its upload is counted in `filesRemovedDuringScan`, not as a failure.

Since 1.5.74 the same hourly pass also removes expired concurrency lease archives (`Election\Concurrency\<key>.json.stale.<LeaseId>.json[.txt]`, renamed on takeover and never read again) whose last write is older than `ElectionClaimRetentionDays`.

Dependency waits are stateful: the orchestrator logs the first wait for a job, logs again only when the blocking dependency list changes, and emits a compact reminder according to `DependencyWaitLogIntervalMinutes`. It no longer writes the same dependency wait message on every scheduler tick. A separate proof-of-life log line is emitted according to `OrchestratorHeartbeatLogIntervalMinutes` (default 30 minutes) while the resident loop is alive.

### Pipeline request archiving and transcript (1.5.74)

Every resident used to re-read every pipeline request on every tick, terminal ones included. On a slow share this took longer than the heartbeat threshold. Since 1.5.74:

- A request seen terminal with every job status read is remembered for the life of the process and no longer re-read. A request with a missing job status file is never remembered (possible transient share error). The request scan refreshes the heartbeat at most once per minute.
- Once per hour, under the shared `Orchestrator-PipelineRunArchive.lock` (one server at a time), requests whose last activity (latest job `UpdatedAtUtc`, activation or cancellation) is older than `PipelineRunArchiveDays` (default 2; `0` disables) are moved to the sibling folder `PipelineRuns-Archive\<BatchId>` (a rename on the same share, under the submission lock). Requests with an active job, a missing status, a `Control.lock` or job status lock, or a name already present in the archive stay in place. Archived requests created more than `PipelineRunArchiveRetentionDays` ago (default 7; `0` keeps them; always above the archive delay) are deleted, except a folder that contains a link. Each pass is bounded by `ElectionClaimRetentionMaxSecondsPerRun`.
- The GUI Requests history lists live and archived requests together, newest first.
- Each resident instance writes a console transcript to `<OrchestratorLogFolderPath>\<SERVER>\Transcripts\SmartM365-Inventory-Orchestrator_<SERVER>_<yyyyMMdd-HHmmss>_<PID>.transcript.log` (minimal header, `OrchestratorTranscriptEnabled`, default on). It repeats the orchestrator log lines and adds what never reaches the log (uncaught errors, module warnings, native output). It is not uploaded to SharePoint and is removed after `OrchestratorTranscriptRetentionDays` (default 14). The orchestrator log stays the reference.
- Mail HTML copies: every script that sends a mail through the common mail helper saves a `<yyyy-MM-dd_HH-mm-ss>_<subject>.htm` copy next to its log under LOG-ALL. Once per hour, under the shared `Orchestrator-MailHtmlRetention.lock`, one resident removes the `*.htm` files older than `MailHtmlCopyRetentionHours` (default 24; `0` disables) in the whole LOG-ALL tree (`LogAllRootPath`), for all scripts, without following links and within `ElectionClaimRetentionMaxSecondsPerRun`. The GUI lists only the last 24 hours of mails, and the SharePoint copies were uploaded directly (not through the mirror state), so they are kept remotely.

### Disk space guard on the DATA share (1.5.75)

A full disk behind the DATA share would stop data, logs and orchestrator state at once. Each resident therefore measures, every `DiskSpaceCheckMinutes` (default 5), the free space of the volume behind `DataAllRootPath` (the shared orchestrator folder when it is not configured). The measure uses `GetDiskFreeSpaceEx`, works on UNC paths, counts the bytes the orchestrator account may write (a share quota is honored) and is abandoned after `DiskSpaceCheckTimeoutSeconds` (default 10) so that a hung share never stalls a tick.

- Below `DiskSpaceBlockFreePercent` (default 10) no new job starts on that server: scheduled occurrences, maintenance catch-up, retries, Pipeline requests and `-Force` all wait. Launches resume only at `DiskSpaceResumeFreePercent` (default 12), so the state does not flap around the threshold. The decision is kept in the state file and survives a recycle.
- Running jobs are never stopped. Supervision, timeouts, operator stops, heartbeat, election, retention, archiving, mail HTML purge and SharePoint uploads continue.
- Nothing is consumed while paused: once launches resume, the latest due occurrence of each job starts once, retries keep their attempt number and Pipeline requests stay queued (no `BlockedPrerequisite`). A request paused longer than `DependencyWaitTimeoutMinutes` may time out its downstream jobs.
- A failed measurement never pauses launches by itself (state `Unknown`; the state file and the job path prerequisites already pause launches when the share is unreachable), but it never lifts an existing pause either.
- `Pending jobs (why they wait)` shows `LowDiskSpace` for each job that would start now. The heartbeat publishes `DiskSpaceState` (`OK`, `Warning`, `Low`, `Unknown`), `DiskSpaceBlocked`, `DiskSpaceFreePercent`, `DiskSpaceFreeGB`, `DiskSpaceTotalGB` and `DiskSpaceDetail`; the GUI Live tab shows `DATA free %` and `Disk space` per server and the dashboard raises a critical item while launches are paused. Peer monitoring does not report missed starts of a paused peer.
- Mails, once for the whole cluster thanks to `Orchestrator-DiskSpaceAlert.json` (shared, under `Orchestrator-DiskSpaceAlert.lock`): launches paused (repeated every `DiskSpaceAlertRepeatHours`, default 6), launches resumed, free space below `DiskSpaceWarningFreePercent` (default 15) and measurement unavailable for 30 minutes.
- The thresholds belong in the central `Orchestrator-Cluster.json` (reloaded without restart, identical on every server); the same keys in the local configuration only serve as defaults. Validation requires 1 to 50 %, block < resume <= warning. `DiskSpaceGuardEnabled=false` disables the guard.

### Daily server acceptance (1.5.81)

Each resident, Active or Inactive, runs the server acceptance test (`Maintenance\SmartM365-OrchestratorServerAcceptance.ps1 -Tenant <tenant>`, see `Maintenance\README.md`) once a day in a hidden child `pwsh` process, under its own account. The run therefore publishes `<server>\Orchestrator-Acceptance.json`, the result that validates the `Functional (acceptance)` column of `Servers and versions`.

- When: `AcceptanceDailyTime` (local time `HH:mm`, default `17:00`) plus 5 minutes per rank of the server in the sorted `ExpectedOrchestratorServers`, so the servers do not test at the same minute. A day missed while the resident was stopped runs as soon as it is back the same day. At the first check after a start, a catch-up run starts when the published result is missing or older than 24 hours (`GeneratedAtUtc`) and no run started in the last 6 hours.
- Since 1.5.82 the acceptance script (and the Core module) goes through the same Authenticode validation as a job launch: in `Enforce` mode an invalid or untrusted signature blocks the run (ERROR in the log, the usual critical mail, no retry the same day); in `Audit` mode it is logged and the run starts.
- Outside the election, `MaxConcurrency`, the server state and the maintenance pause: it is read-only and takes no job slot. Never two runs at a time on a server: the PID and start time are kept in the state file, so a recycled resident follows the run started by the previous instance.
- Limit 60 minutes (a normal run takes 1 to 3 minutes, up to about 15 when Adaxes blocks); after it the process tree is stopped and a WARN is logged. Optional local key `AcceptanceDailyTimeoutMinutes` (not in the templates, minimum 5).
- Orchestrator log: start (reason daily or catch-up, PID, log path), end with the exit code (0 = PASS or WARN, INFO; 1 = at least one FAIL, WARN) and duration. The console output of the run goes to `Acceptance-<server>_<yyyyMMdd_HHmmss>.log` in the job log folder, its exit code to the same name plus `.exitcode` (kept across a recycle); both follow `JobLogRetentionDays`. No mail and no Teams notification: a failing capability shows in `Not functional`.
- Keys `AcceptanceDailyEnabled` (default `true`) and `AcceptanceDailyTime` belong in the central `Orchestrator-Cluster.json` (reloaded without restart); the same keys in the local configuration only serve as defaults. Validation rejects a time that is not `HH:mm` and a non-boolean `AcceptanceDailyEnabled`.

Offline check: `pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365OrchestratorAcceptanceDailyOffline.ps1`.

### Active and inactive servers (1.5.76)

Each server of `ExpectedOrchestratorServers` is `Active` or `Inactive` in `ServerStates` of the central `Orchestrator-Cluster.json`:

```json
"ExpectedOrchestratorServers": ["SRV01", "SRV02", "FILE01"],
"ServerStates": { "SRV01": "Active", "SRV02": "Active", "FILE01": "Inactive" }
```

- An `Inactive` server runs as a normal resident (heartbeat, peer monitoring, maintenance, disk space guard, mails, SharePoint mirror copy, retention) but takes no job: it is never an election candidate and never launches a `Pinned`, legacy, `Manual` (`-Force`) or Pipeline job, never adopts a retry offered by another server and publishes no pending job; peers raise no `JobNotStarted` incident for it. Jobs already running when it becomes Inactive finish normally (they are re-adopted after a recycle as usual).
- A server without an `Active` entry is `Inactive`: a server added later (GUI `Add server`, or a hand edit of `ExpectedOrchestratorServers`) never takes jobs before it has been checked and activated. When `ServerStates` is absent (cluster written before 1.5.76), every declared server is `Active`; the first 1.5.76 resident to start publishes that explicitly (versioned and audited like a GUI publication, `Migration: explicit ServerStates...`) without touching the jobs file.
- The state is published by each resident in its heartbeat (`ServerState`, `ServerStateProtocol = 1`) and capability document (`ServerState`); a planner excludes a server that is Inactive in the cluster or that published `Inactive` itself. A state change triggers one full rebalance, and the server whose state changed republishes its capabilities at once. The start log says `Server inactive: no job will be launched on <server>` (INFO, once per instance since 1.5.77).
- Validation: values `Active` or `Inactive` (error otherwise); warnings for a declared server without entry, an entry for a non-expected server, no Active server at all, and an enabled `Pinned` job on an Inactive server (it waits until the server is Active).
- GUI 1.6.26: `Configuration` > `Servers and versions` shows a `State` column (inactive rows greyed) and an `Active (takes jobs)` box under `Selected server`; `Add server` adds the server Inactive; `Apply server settings to draft` then `Publish changes` apply it. GUI 1.6.27: `Add server` publishes at once (after a confirmation, cluster file only, from the published configuration, so other unpublished draft changes stay in the draft); the 60-second auto-refresh also refreshes `Servers and versions` and reloads every view when the configuration was published elsewhere, unless the draft has unpublished changes (kept; `Refresh` asks before discarding them); `Validate draft` is gone: `Publish changes` validates first (errors block, warnings are shown in the confirmation). Weight, Policy and Capabilities follow the orchestrator version in the grid; the CPU and memory chart is taller and the configuration versions fill the right column. GUI 1.6.28: `Servers and versions` is the first `Configuration` sub-tab and is shown by default (before `Settings`). GUI 1.6.29: the Servers grid spans the full width, with the chart and the server panel below it (the panel scrolls on low windows); in `Operations` > `Live` the maintenance text sits left of its Reason box and buttons, and `Stop reason` sits right of the `Running jobs` title. GUI 1.6.30: the Servers grid is at least 210 px high (340 max) and the chart below fills the free height. GUI 1.6.31: `History` shows one `Time` column (start of the run, or its scheduled time when it never started) plus `Scheduled` (the occurrence, which differs for catch-up, retry, forced or pipeline runs), and `Duration (min)`; CSV and HTML exports use the same columns. `Operations` > `Live` shows a `Jobs` column (`Active`, `Inactive`, `... (applying)` until the resident has reloaded the configuration). GUI 1.6.32: before activating a server, `Selected server` offers `Test this server` and `Test as service account` (runas with the account of the orchestrator scheduled task), which run the manual entry `Orchestrator-ServerAcceptance` (`Maintenance\SmartM365-OrchestratorServerAcceptance.ps1`, see `Maintenance\README.md`): a limited real read per capability, nothing kept and nothing written to the tenant. The test reads from the computer it runs on, so the buttons are enabled only when the selected server is the computer of the GUI; the entry is also listed in `Operations` > `Manual launches` and in `SmartInventory.cmd` (advanced). GUI 1.6.34: `Servers and versions` separates present and functional capabilities. `Present (probe)` lists the capabilities ready for the orchestrator probes (`Orchestrator-Capabilities.json`); the election uses only these. `Functional (acceptance)` lists the capabilities that passed (PASS) the last complete acceptance test (all capabilities, as the buttons and `Manual launches` run it; a partial `-Capability` run publishes nothing) run as the account of the orchestrator scheduled task (`Test as service account`), `Not functional` those in WARN or FAIL, and `Acceptance` the time, account and version of that run. The acceptance test keeps only this result per capability, in `<server>\Orchestrator-Acceptance.json` of the shared orchestrator folder; a run under another account goes to `Orchestrator-Acceptance.OtherAccount.json` and is shown as `Not validating`, so it never hides the service account result. These columns are display only. Offline check: `Tests/Test-SmartM365OrchestratorAcceptanceDisplayOffline.ps1`.
- GUI 1.6.26 also adds `Operations` > `Jobs` > `Run now on this computer with service account`: the same command as `Run now`, started with `runas.exe /user:<account>` in its own console, which asks for the password (the GUI never sees it). The account is read from this computer's orchestrator scheduled task (`SmartM365 Inventory Orchestrator - <Tenant>` first); no task, or a managed account (name ending with `$`, no password), is refused with an error.
- Update every resident to 1.5.76 before setting a server Inactive: an older resident ignores `ServerStates` and could still elect it. Offline check: `pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365OrchestratorServerStateOffline.ps1`.

### Distributed peer monitoring

Every resident server independently monitors the other servers listed in `ExpectedOrchestratorServers`. When that list is empty, the global `AllowedServers` list is used. The local server is excluded from its own peer checks.

Since 1.5.78: each issue is confirmed on its own after `PeerMonitoringConfirmationChecks` consecutive checks (an issue that appears or clears elsewhere no longer restarts the count of the others); unconfirmed observations are logged as INFO (`Peer monitoring candidate issue: ... (1/2)`), only confirmed issues and sent alerts are WARN. Alerts and recovery mails are sent once for the whole cluster: the alerts already sent are shared in `Orchestrator-PeerAlert.json` under `Orchestrator-PeerAlert.lock`; an observer that finds an issue already alerted by another server within `PeerAlertReminderMinutes` only logs it, and the first observer that recovers sends the recovery mail and clears the shared entries (entries older than two reminder periods expire). Offline test: `Tests/Test-SmartM365OrchestratorPeerAlertOffline.ps1`.

Since 1.5.79: before raising `JobNotStarted` for a peer, the monitor also looks at every other server still in the election (heartbeat not older than `ElectionServerExclusionMinutes`) and at the jobs running locally. An occurrence running there, or listed in its `PendingJobs` as `PendingRetry`, `WaitingConcurrency`, `BlockedByServerConcurrency`, `LowDiskSpace`, `BlockedByConcurrencyKey` (lease still valid) or `WaitingDependencies` (within the dependency wait timeout), is not a missed start: after an election change the previous owner may still hold it. A dependency wait beyond the timeout is still reported as `JobWaitingTooLong`, on the server that holds the wait. Heartbeat and state files are read with a short retry (250/500/1000 ms) on a sharing violation. Offline test: `Tests/Test-SmartM365OrchestratorElectionStabilityOffline.ps1`.

The monitor first validates access to the shared orchestrator root. A storage-access failure produces one `MonitoringUnavailable` incident instead of falsely declaring every peer down. For each peer, it then checks the shared `Orchestrator-Heartbeat.json`; a missing, invalid or older-than-threshold heartbeat is confirmed across consecutive checks before an alert is sent. Since v1.5.32, the heartbeat age is measured at read time rather than at the start of the scheduler tick, so a slow tick no longer makes a peer heartbeat look older or "in the future"; a timestamp more than two minutes ahead still reports a real clock problem.

Since v1.5.34, the heartbeat publishes a `Lifecycle`: `Starting` (lock acquired, history scan, capability probe, election and job re-adoption; refreshed between these steps; since Distributed 1.1.19 the startup history scan skips a claim or lease that disappears between its listing and its read, typically a lease released by a peer, and logs it instead of stopping with a fatal error; any other read failure stays fatal), `Running` (tick loop) or `Recycling` (written after a planned exit for a runtime update or `MaxLifetimeHours`). Peers do not report a `Recycling` heartbeat as stale for `PeerRecycleGraceMinutes` (default 15, never shorter than `PeerHeartbeatStaleMinutes`) and the election keeps its assignments during that window, so a normal restart no longer sends an alert and a recovery email. `Starting` and `Recycling` peers are not audited for `JobNotStarted`. A planned recycle also skips the operational mirror in its final SharePoint upload; the next instance runs it. A manual stop or a fatal error does not publish `Recycling` and is alerted as before.

Since v1.5.91, a planned recycle skips all final SharePoint uploads, not only the operational mirror. The outgoing instance records its pending log, state, history and mail HTML paths in server state before the resident lock is released; the next resident retries at most one deferred artifact per periodic pass and removes it from that list only after a confirmed upload. Files remain on the shared storage. If state persistence fails, the list cannot be guaranteed across a restart. The runtime-update notification uses a 15-second shared Graph network deadline; for SMTP or Both the notification is skipped with a warning because the mail helper has no equivalent bounded SMTP operation. Notification failure does not stop the recycle. Child jobs remain detached and are re-adopted on restart.

Since v1.5.92 (Distributed 1.1.27), every claim, lease and heartbeat read in the Distributed module is retried after 250, 500 and 1000 ms when Windows reports a sharing or lock violation (Win32 32 or 33), because peers replace these files atomically while others read them. A missing or invalid file is not retried and still surfaces. If a dependency claim is still locked after these retries, the dependent job waits for the next tick and the orchestrator logs a WARNING; before this version such a read stopped the resident orchestrator with a fatal error. Offline test: `Tests/Test-SmartM365OrchestratorSharedDependenciesOffline.ps1`.

Since v1.5.93, a single orchestrator sends the shared report mail queue (`ReportMailSchedule`). The dispatcher is the first server by name that is Active in the cluster `ServerStates` and live by the election rule: a valid capability document and a fresh heartbeat. Inactive servers never send the queue. They still send their own operational mails. If the dispatcher stops, its heartbeat goes stale or it is set Inactive, the next Active live server takes over at the following tick. Each server logs the current dispatcher once per change. If peer documents cannot be read, an Active server keeps sending and logs one WARN. Each queued message keeps its own exclusive lock and Sending/Sent state, so an overlap during a change of dispatcher cannot send it twice. Before this version, every resident orchestrator, including Inactive ones, processed the queue at the same time. That produced Busy and Invalid counts in the logs, but no duplicate. Offline test: `Tests/Test-SmartM365OrchestratorReportMailDispatcherOffline.ps1`.

Since Core 1.0.129 (GUI 1.6.42), `ReportMailSchedule` can define business hours with `Days` and `NotAfter` (for example Monday to Friday, `NotBefore` 08:00, `NotAfter` 19:00). Outside the window, SmartInventory and orchestrator mail goes to `Smart365Administrators` only; a report also queues a copy for its other recipients, delivered when the window opens. Only the latest queued copy per collector script, recipients and subject (digits ignored) is delivered; older copies are closed as superseded. Errors, operational and maintenance notices are not caught up. User communication campaigns are not affected. Without `Days` and `NotAfter`, the previous daily `NotBefore` cutoff is unchanged. The GUI shows the window state next to the mail routing.

The automatic reports that support cadence read `ReportMailCadence` from their own script JSON. Time and weekday use Europe/Paris. `{ "Mode": "Daily" }` permits a report on every calendar day. `{ "Mode": "SelectedDays", "Days": ["Monday"] }` permits Monday only, and the array can list several English weekdays. Each authorized day has one automatic submission per tenant and report scope. Collection, manual send overrides, existing enable flags, and incident notification rules are independent of cadence. The scheduled orchestrator summary also requires `SendDailySummaryEmail` and uses `DailySummaryTime`.

To edit a cadence, open **Configuration > Report mail cadence** in the Orchestrator GUI. Select a script, choose `Daily` or `SelectedDays`, then click **Save cadence**. The editor shows whether the value comes from the installed template or the script configuration. A save updates only the cadence in the corresponding script configuration. Use **Refresh** if the file changed since it was displayed. Changes apply to profiles using that file. A missing configuration is initialized from its shipped template when saved.

In **Planning** or **Operations > Jobs**, select a report-capable job and click **Send mail only**. The same action is available for scripts in **Configuration > Report mail cadence**. Choose **Smart365Administrators only** or **Configured recipients**; the latter follows the existing mail restrictions. The worker rebuilds the message from the current published exports or job history, with no inventory collection. Existing mail-only renderers are reused for Teams, SharePoint Online, Licensing, and the orchestrator. The other nine reports use the same HTML and attachment builders as their scheduled sends. They use the latest exports and, where needed, report inputs recorded during normal collection under DATA-LAST/.report-input. This includes run timestamps, comparisons and upload verification. Older exports without sufficient inputs must wait for the next normal collection. The worker refuses a mismatch between the current data and the recorded inputs. It builds mail attachments in temporary protected storage and removes them after the send.

Defaults are Monday for most reports, Monday through Friday for EXO Quarantine and Workplace Evidence Prepare, and daily for the orchestrator execution summary. The licensing tenant report and all configured domain reports use the same weekday policy with independent submission state. Automatic submission state lives in the tenant's `LogAllRootPath\ReportMailCadence`. The global delivery window still controls the route and earliest delivery time. Cadenced queued copies expire at midnight in Paris and a missed day is not caught up. A job must run on an eligible day to produce its report. The Free/Busy job template schedules the weekly check on Monday to match its default mail cadence. Existing job manifests that still use Sunday require an explicit schedule update.

Since v1.5.35, before requesting the shared `ConcurrencyKey` of an elected job, the scheduler reads the occurrence's shared claim. An occurrence already running on another server within its `SafeUntilUtc` is logged once as handled by that server instead of `BlockedByConcurrencyKey`; a finished claim (including `CompletedWithWarnings`) is recorded as handled by the peer. An expired claim still goes through the atomic claim and its safe takeover. The startup log now separates jobs added from the template and template settings added to existing jobs.

When the heartbeat is healthy and `PeerJobMonitoringEnabled` is true, the monitor reads the peer state and compares enabled jobs assigned to that server with their latest expected occurrence. Before raising `JobNotStarted`, it checks the occurrence's shared claim; terminal claims and non-expired `Claimed`, `Running` or `RetryScheduled` claims suppress the false alert even if the current plan owner differs from the server that handled the occurrence. Running jobs, pending retries, valid dependency waits, `BlockedByServerConcurrency` capacity waits and a valid `BlockedByConcurrencyKey` lease are not reported as missing. If the peer heartbeat briefly omits that pending item, the monitor verifies the shared concurrency lease directly before alerting. An expired or invalid concurrency lease is reported separately as `ConcurrencyBlockStale`. Disabled/manual jobs are excluded. Server-health alerts and job-schedule alerts are sent separately. Each stable server/job issue has its own reminder timestamp, so a changing queue does not resend every previously reported issue. A recovery email follows consecutive healthy checks. Since v1.5.33, a due occurrence newer than the expected one also covers it, so an hourly job waiting for dependencies during the launch grace is no longer reported as `JobNotStarted`; a wait longer than `DependencyWaitTimeoutMinutes` is still reported.

The heartbeat also publishes the health of the per-server state persistence. If a temporary SMB lock survives all configured retries, the resident process stays alive and continues supervision, heartbeat and peer monitoring, but pauses new launches until the state file can be written again. Healthy peers report this as a separate `StatePersistenceUnavailable` server-health issue.

Recommended production values for the three-server deployment (`SRV01`, `SRV02` and `EXCH01` are placeholders for the real computer names):

```json
"PeerMonitoringEnabled": true,
"PeerJobMonitoringEnabled": true,
"ExpectedOrchestratorServers": ["SRV01", "SRV02", "EXCH01"],
"PeerMonitoringCheckIntervalSeconds": 60,
"PeerHeartbeatStaleMinutes": 5,
"PeerMonitoringConfirmationChecks": 2,
"PeerJobStartGraceMinutes": 15,
"PeerRecycleGraceMinutes": 15,
"PeerAlertReminderMinutes": 240,
"PeerAlertMailRetryMinutes": 15,
"PeerRecoveryEmailEnabled": true,
"MaxConcurrencyByServer": {
  "SRV01": 6,
  "SRV02": 9,
  "EXCH01": 6
},
"AtomicWriteRetrySeconds": 30
```

The committed `SmartM365-Inventory-Orchestrator.local.json.template` keeps every server-keyed setting empty (`AllowedServers`, `ExpectedOrchestratorServers`, `MaxConcurrencyByServer`, `ElectionWeightsByServer`, `ServerJobPolicies`). Template enrichment adds missing keys recursively inside nested objects, so an example server name in the template would be copied into every runtime configuration at the next start.

Each healthy server sends its own peer alert. Consequently, if one server is down in a three-server deployment, both surviving servers send an independently sourced alert.

### Authenticode validation

Authenticode validation is optional at engine level, but the shipped local template enables Audit mode with the repo public certificate. It is intended to complement ACL hardening, not replace it: the code folder must still be read-only for the orchestrator service account and ordinary users.

When `AuthenticodeValidationEnabled=true`, the orchestrator checks signatures before each job launch:

- the job `.ps1` file;
- `SmartM365.Core.psd1` and `SmartM365.Core.psm1` when `AuthenticodeCheckCoreModule=true`;
- the Windows PowerShell 5 compatibility module files for `PowerShellEdition = "WindowsPowerShell"` jobs when `AuthenticodeCheckWindowsPowerShellModule=true`.

`AuthenticodeValidationMode` supports:

- `Audit`: log warnings for unsigned, invalid or untrusted files, but still launch the job;
- `Enforce`: reject the launch when validation fails and send a critical orchestrator email.

`AuthenticodeAllowedThumbprints` may stay empty to trust any valid signer trusted by Windows. When populated, only those signer thumbprints are accepted. The orchestrator never signs files; signing is a deployment step after repo updates.

The public self-signed certificate is stored in the repo root under `Certificates`; this is safe because it does not contain the private key. When `AuthenticodeInstallTrustedCertificates=true`, the orchestrator imports only configured certificate files whose thumbprint is allowed into `CurrentUser\Root` and `CurrentUser\TrustedPublisher`, so scheduled-task service accounts can validate signatures without manual certificate-store setup. Since 1.5.77 a store is skipped when the certificate is already in the matching `LocalMachine` store: a scheduled task cannot confirm an addition to `CurrentUser\Root`, so on a new server run `Install-WorkplaceCloudHub-CodeSigningCertificate.cmd` once, elevated, from the repository share (it needs the `Certificates` folder next to it).

Repository signing is handled by `Sign-WorkplaceCloudHubRepositoryPowerShellScripts.ps1`. Before signing, it normalizes PowerShell files to CRLF, validates `contact@workplacecloudhub.com`, and requests a DigiCert timestamp countersignature. The local Git hook path is `.githooks`; the `pre-push` hook runs the signing helper before a push and blocks the push when signatures changed, so the updated signatures must be committed first. The hook only inspects PowerShell files changed by the pushed commits (`-PathListFile`): untracked files are never touched, and a pushed file with uncommitted changes is left untouched, so the push is refused unless its committed version is already validly signed. A push without PowerShell changes skips signing. Manual runs without `-PathListFile` still inspect all tracked files (plus untracked ones with `-IncludeUntracked`). The end-to-end test is `.githooks/Tests/Test-PrePushSigning.ps1`.

For the default machine-wide trust install, run from an elevated PowerShell session:

```powershell
& "C:\Program Files\PowerShell\7\pwsh.exe" -NoProfile -ExecutionPolicy Bypass -File ".\Install-WorkplaceCloudHub-CodeSigningCertificate.ps1"
```

For an explicit user-scoped install:

```powershell
& "C:\Program Files\PowerShell\7\pwsh.exe" -NoProfile -ExecutionPolicy Bypass -File ".\Install-WorkplaceCloudHub-CodeSigningCertificate.ps1" -StoreLocation CurrentUser
```

## Design

### Execution model

- One resident instance per tenant, bounded lifetime (`MaxLifetimeHours`, default 24), exit code 0 on recycle.
- 60-second tick: reload the manifest if it changed on disk, supervise running children, compute due occurrences, launch jobs, send the optional daily summary, rewrite the heartbeat, save state.
- Since v1.5.60, a job whose definition in `Orchestrator-Jobs.json.template` declares `Runtime` or `Execution` runs through the catalog engine `SmartM365.Inventory.Launch.psm1`: the supervisor child runs in that runtime, resolves the job (catalog launch fields, published `Arguments` and `Execution.Mode`), prepares the local cache when the mode is `LocalCache`, and appends the script output to the job log. The job log shows `Launch mode: CatalogEngine`, the effective execution mode with its source (and zone for `Auto`), the cache candidates, then the cache folder actually used. Its `LauncherPath` is ignored (logged); the launch prerequisites and Authenticode validation check the module instead of the launcher. Since v1.5.61 the launch is refused (`LaunchFailed`) when the catalog script differs from the manifest `ScriptPath`, and the engine refuses a script other than the one validated, so Authenticode always covers the script that runs; the local cache is hardened (see the SmartInventory README). Other jobs keep the `ScriptPath` launch, or `LauncherPath` with a deprecation warning.
- Every job runs in its own detached child process (`-NoProfile -ExecutionPolicy Bypass`), which also isolates module/assembly conflicts between scripts (Graph SDK vs MSAL). Before launch, optional Authenticode validation can audit or enforce signatures on the job script and SmartM365 modules. The engine is `pwsh` by default; jobs with `PowerShellEdition = "WindowsPowerShell"` run in `powershell.exe` 5.1 instead (required by the Exchange on-premises scripts). Since v1.5.55 the 5.1 child first repairs the `PSModulePath` it inherits from the PowerShell 7 orchestrator: Windows PowerShell modules (`$PSHOME\Modules`) come first and the `PowerShell\Modules`, `PowerShell\7*\Modules` and `Documents\PowerShell\Modules` folders are removed (other entries, such as `Documents\WindowsPowerShell\Modules` and `Program Files\WindowsPowerShell\Modules`, are kept). Otherwise the PowerShell 7 build of `Microsoft.PowerShell.Security` is found first and `Get-Acl` or `Get-AuthenticodeSignature` fail in 5.1. The prefix is visible in the job log (`Child command`); the orchestrator process and `pwsh` jobs keep their environment. Offline test: `Tests/Test-SmartM365OrchestratorWindowsPowerShellModulePathOffline.ps1`.

### Distributed assignment, capabilities and election

`AssignmentMode` controls ownership:

- `Elected`: the normal multi-server mode. The server is selected automatically from live candidates that satisfy every `RequiredCapabilities` and `RequiredGraphAppRoles` value.
- `Pinned`: legacy-style fixed ownership. Exactly one explicit `AllowedServers` value is required.
- `Manual`: never launched by the schedule, catch-up or retry loop. An explicit `-Force <JobName>` may launch it manually and still honors local overlap/concurrency guards. Since 1.5.58 it is also refused (`-Force refused ... required capabilities not ready on this server`) unless this server's effective capabilities, after launch-prerequisite blocks, include every `RequiredCapabilities` value; unknown capabilities fail closed. Manual jobs without `RequiredCapabilities` are unchanged.
- Missing `AssignmentMode`: compatibility mode for older manifests; the previous effective `AllowedServers` behavior is retained.

Each resident server generates `Orchestrator-Capabilities.json` itself. The default `ReadOnly` probe mode uses isolated, time-bounded child PowerShell processes and read-only checks for `Graph`, `EXO`, `AD`, `ExchangeOnPrem`, `SharePointOnPrem` and `TeamsPowerShell`; `SharedRuntime` verifies write access to the shared election folder. `SharePointOnPrem` (v1.5.58, Distributed 1.1.15) is ready when the SharePoint Server snap-in `Microsoft.SharePoint.PowerShell`, used by the SharePoint on-premises collectors, is registered and `Get-SPFarm` answers in a child Windows PowerShell 5.1 process under the orchestrator account (the account therefore needs SharePoint Shell access to the farm); the `Static` probe mode checks only the snap-in registration. On a server without SharePoint Server the probe fails fast. Since v1.5.59 (Distributed 1.1.16), a capability that is unavailable only because its component is absent (SharePoint or Exchange snap-in not registered, `MicrosoftTeams` module not installed) is marked `ComponentMissing` in the capability results and logged as INFO `Capability <Name> not available on this server (component not installed)`; it therefore no longer appears among the warnings of the Events tab or the dashboard. A component that is present but fails (farm or Exchange unreachable, module too old, timeout, authentication) stays a WARN `Capability <Name> unavailable`. Graph readiness also records the application roles returned by the app-only connection. `TeamsPowerShell` (Distributed 1.1.24) connects app-only with the application certificate and reads `Get-CsPhoneNumberAssignment -Top 1`, the call of `M365-TeamsPhonePstnUsage-Inventory`. The probe connects first, at script level, then looks for the cmdlet; a module that still lacks it after the connection is not ready. Before, the probe called `Get-CsTenant`, which the job does not use, so a server could be ready without being able to run the job, or the reverse. `Adaxes` (v1.5.70, Distributed 1.1.18) is ready when the Adaxes PowerShell module, installed from the Adaxes installer, loads in a child PowerShell 7 process and exposes `Get-AdmUser`; the probe has no Adaxes service name, so access to the service is checked by the job itself. A missing module is `ComponentMissing`. `Python` (v1.5.80, Distributed 1.1.23) is ready when the command of `PreparedPythonCommand` in the `WorkplaceEvidence-Prepare` configuration (`PreparedEvidence\SmartM365-WorkplaceEvidence-Prepare.local.json`, read where the job reads it, never migrated; `python` when the file or the key is absent) is found in the PATH of the orchestrator account and prints a version of at least 3.10 (`-c` printing `sys.version_info`, at most 30 seconds, same check in `Static` and `ReadOnly` modes). A command that is not found, or that resolves to the Microsoft Store alias (`WindowsApps`, no version), is `ComponentMissing`; a version below 3.10, a timeout or a command that prints no version stays a WARN. No module is installed and no token, certificate private key or secret is written to the capability document.

#### Launch prerequisites (v1.5.54)

Capability probes run every `CapabilityRefreshMinutes`. Since v1.5.54 the orchestrator also checks the prerequisites of each job on the launching server just before it takes the concurrency lease or the occurrence claim, for every mode (`Elected`, `Pinned`, legacy, `-Force` and GUI pipeline requests):

- application certificate, for jobs requiring `Graph`, `EXO` or `TeamsPowerShell`: present in `Cert:\CurrentUser\My` or `Cert:\LocalMachine\My`, not expired, with a private key that the service account can use (a test signature is computed);
- job script and launcher readable (runtime share);
- tenant data roots `DataAllRootPath`, `LatestCsvFolderPath` and `LogAllRootPath` readable and writable (a temporary file is created and deleted);
- optional per-job `RequiredPaths`.

Results are cached `PrerequisiteCacheMinutes` (default 5) and each share check is bounded by `PrerequisitePathTimeoutSeconds` (default 10), so an unreachable share cannot stall a tick. When a prerequisite is missing, the occurrence is not launched and not consumed: no lease, no claim, no `Success`; the run history gets one `BlockedPrerequisite` row per occurrence and the log states the reason. A certificate failure withdraws `Graph`, `EXO` and `TeamsPowerShell`, a data root failure withdraws `SharedRuntime`, and a job-specific failure (script, launcher, `RequiredPaths`) publishes the job in `BlockedJobs`; the capability document is rewritten at once so the election reassigns elected jobs to another eligible server. `Pinned` and legacy jobs stay due on their server, `-Force` is refused, and a pipeline request waits for another eligible server and becomes `BlockedPrerequisite` after the dependency wait timeout. Blocks are persisted in the state, re-checked every cache period, and lifted (capabilities published again) as soon as the check passes. One alert email lists the missing prerequisites, repeated every `PrerequisiteAlertRepeatHours` (default 24) while they persist, and a recovery email follows. The heartbeat and the capability document expose `PrerequisiteBlocks`; the daily execution summary shows each server's certificate expiry and open blocks.

`CertificateExpiryWarningDays` (default 30, `0` disables) sends at most one warning email per server and day when the certificate expires within that many days. `LaunchPrerequisiteChecksEnabled` (default `true`) disables the launch-time checks.

The planner assigns each elected job on its own. `DependsOn` constrains execution order through shared occurrence claims, not placement, so a parent and its dependents can run on different servers. Daily load is schedule frequency multiplied by the median successful duration from the shared job-run history; `EstimatedDurationMinutes` is the fallback. It assigns the largest new or explicitly rebalanced components first to the least normalized load. An existing owner is sticky only while the complete live-capable server set remains unchanged and the preceding plan contains no unassigned group. A server joining or leaving the eligible set, an incomplete plan, a legacy plan, a jobs/cluster configuration publication, or a new `Orchestrator-RebalanceRequest.json` request therefore triggers one full weighted rebalance. Once the server set is stable and the latest request is acknowledged by `AppliedRebalanceRequestId`, the one-minute plan lease refresh keeps the same `PlanId` and does not move jobs merely because duration medians changed. `ElectionWeight` is the local default capacity, while `ElectionWeightsByServer` lets the same JSON be deployed everywhere with per-server weights; a weight of `1.10` gives a server about 10% more target capacity than `1.00`.

Since 1.5.79 the eligible server set is stable against a slow share. A server leaves the plan only when its heartbeat is older than `ElectionServerExclusionMinutes` (optional key of the cluster or local configuration, not in the templates, default 15, never shorter than `PeerHeartbeatStaleMinutes`), instead of `PeerHeartbeatStaleMinutes` before; a planned recycle keeps the longer of this window and `PeerRecycleGraceMinutes`. A capability or heartbeat file that cannot be read after a short retry keeps the last known state of that server until its last good heartbeat is older than the same window (logged once as INFO). The shared plan is also read with that retry; when it still cannot be read, the last plan read successfully is kept (logged once as INFO) and the planner does not rewrite the plan from a copy it could not read, so a sharing violation no longer reshuffles every job or fails elected jobs closed. Without any plan read since the start, elected jobs still fail closed. Peer monitoring still reports `HeartbeatStale` after `PeerHeartbeatStaleMinutes`.
`ServerJobPolicies` applies an operational allow policy after technical capability detection. `OnlyJobsRequiring` means that every individual job in a dependency component must explicitly require every listed capability before that server can become a candidate. The policy is also published in the server capability document, so another planner respects the server's own restriction even when additional modules or permissions are detected. For example, the following reserves one server for Exchange Server on-premises workloads (Exchange 2016, 2019 or Subscription Edition) without allowing AD-only, Graph, EXO or Teams jobs:

```json
"ServerJobPolicies": {
  "EXCH01": {
    "OnlyJobsRequiring": ["ExchangeOnPrem"]
  }
}
```

A SharePoint Server farm member is reserved the same way with `"OnlyJobsRequiring": ["SharePointOnPrem"]` (GUI 1.3.17: `Servers and versions`, policy `SharePointOnPrem`). Its SharePoint on-premises jobs must then require `SharePointOnPrem` (normally with `SharedRuntime`). Update every resident to 1.5.58 before publishing a job or policy that uses `SharePointOnPrem`: an older resident rejects the reload as an unknown capability and keeps its previous configuration. Offline check: `pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365OrchestratorSharePointOnPremCapabilityOffline.ps1`.

`WorkplaceEvidence-Prepare` requires `Python` since the v1.5.80 template (`SharedRuntime`, `Graph`, `Python`), so a server without Python 3.10+ is no longer elected for it (before, the job could be elected there and failed). `Python` is the only template-synced capability: at startup, a resident adds it to the existing job of the central manifest when the template requires it (it is never removed; other capabilities of existing jobs stay as published). Deploy 1.5.80 to every resident at once: a resident still on an older version rejects the manifest reload as an unknown capability and keeps its previous configuration until its own automatic runtime update recycle. Before that start, check that at least one Active server has Python 3.10+ (`Orchestrator-ServerAcceptance`, `Modules` check): without one, `WorkplaceEvidence-Prepare` stays unassigned. `Python` is also accepted in `OnlyJobsRequiring` (GUI 1.6.33: `Servers and versions`, policy `Python`). Offline check: `pwsh -NoProfile -ExecutionPolicy Bypass -File ./SmartM365/Tests/Test-SmartM365OrchestratorPythonCapabilityOffline.ps1`.

Before launching an elected occurrence, the owner must create its shared claim with `FileMode.CreateNew`. If shared storage or the plan is unavailable, the elected job stays queued (fail closed). A different server may take over only after `TimeoutMinutes + ElectionClaimGraceMinutes` has expired and the original owner's heartbeat is stale. Terminal claims are never taken over. When another owner already completed the occurrence, the current owner synchronizes that terminal claim into its local state instead of retrying every minute; peer monitoring also accepts terminal or still-safe active claims as proof that the occurrence is handled.

### Detached jobs and re-adoption (jobs longer than 24 hours)

- The child process redirects all of its output streams (`*>>`) into the per-run job log itself; there is no pipe to the orchestrator, so the child fully survives an orchestrator exit.
- The state file records the child PID and StartTime while a job is `Running`.
- On shutdown (lifetime reached or task stopped), the orchestrator stops launching new jobs, saves state and exits with code 0 WITHOUT waiting for or killing running jobs.
- On startup, the new instance checks each `Running` entry: if the PID still exists, is `pwsh`, and its StartTime matches the recorded one (5-second tolerance), the process is re-adopted and supervision resumes (timeout counted from the original StartTime, exit code read at the end). If the process is gone, the run is marked `Interrupted`, the retry policy applies and a notification is sent.
- The per-job overlap guard relies on the state file and re-adopted PIDs (not on process memory), so it stays effective across recycles, including for jobs longer than 24 hours that span several orchestrator lifecycles.

### Scheduling

- `Daily` with one or several `Times` per day, or `Weekly` with `DaysOfWeek` + `Times`.
- `MissedRunPolicy`:
  - `RunOnce` (default): a missed occurrence (orchestrator stopped or server off at the scheduled time) is caught up exactly once at restart. Several missed occurrences collapse into a single catch-up run (the most recent one).
  - `Skip`: missed occurrences are recorded as `Skipped` at startup and the job waits for its next occurrence.
- Elected `RunOnce` catch-up (1.5.53): before launching a due occurrence of an `Elected` job, the owner reads the shared claims of that job. When the cluster already holds a `Success` or `CompletedWithWarnings` claim for a newer occurrence, or one whose run started at or after the due occurrence (late catch-up, forced or pipeline run), the due occurrence is recorded as `Skipped` with the covering claim in the log and is not launched. This prevents a new owner, after an election change or a schedule change (for example 08:30 moved to 07:45), from replaying the previous day's occurrence that another server already covered. The same occurrence is still handled by its own shared claim; failed, running, unreadable or inconsistent claims never cover, so the occurrence then runs as before. Offline test: `Tests/Test-SmartM365OrchestratorElectedCatchUpOffline.ps1`.
- A brand-new job (no state yet) is initialized fast-forwarded: occurrences from before the job existed are not treated as missed. Note: re-enabling a long-disabled `RunOnce` job may trigger one catch-up run of its most recent occurrence (within the 8-day lookback window).
- Occurrences are computed in server local time.

### Concurrency, queueing, dependencies, overlap

- Global `MaxConcurrency` (default 2 in code, 6 in the production local configuration), optionally overridden for the current host through `MaxConcurrencyByServer`. Jobs due beyond the limit stay queued (their occurrence remains due, never lost), are published as `BlockedByServerConcurrency`, and start as soon as a slot frees. Re-adopted jobs count toward the limit. The committed template leaves this map empty; the three-server example above (`SRV01=6`, `SRV02=9`, `EXCH01=6`) shows the expected shape, and the real map must be set in the local runtime configuration of all three servers.
- `ConcurrencyKey` is enforced through an atomic lease in shared storage. Jobs sharing the key cannot run simultaneously anywhere in the cluster. A waiting occurrence is published as `BlockedByConcurrencyKey`; the lease follows detached/re-adopted jobs, is atomically aligned with the active timeout deadline after every recycle, and is released when the run ends, including before a retry delay. On the server that already runs a job with the same key, the local guard defers the occurrence before its dependencies are evaluated; since v1.5.56 this wait is logged once per occurrence at INFO (`Job <name>: occurrence <time> waits because ConcurrencyKey '<key>' is held by <job> on this server ...`), while a forced request keeps its existing warning. Offline test: `Tests/Test-SmartM365OrchestratorConcurrencyWaitLogOffline.ps1`.
- `DependsOn`: jobs due at the same occurrence run chained in topological order (the manifest is rejected at load time on a cycle). A dependent waits while a parent is running, due, or pending a retry. If a parent with `ContinueOnError=false` finally fails, dependents due at the same occurrence are marked `BlockedDependencyFailed`. If a dependency wait exceeds `DependencyWaitTimeoutMinutes`, the occurrence is marked `BlockedDependencyTimeout`.
- Overlap guards:
  - Resident lock: acquisition and stale recovery use an exclusive guard handle; uncertainty refuses acquisition with exit code 3. See the re-adoption and resident lock safety section.
  - Per job: a job still running at its next occurrence is not relaunched; the occurrence is marked `Skipped` with a warning in the log and the summary.

### Capability recovery after transient failures

When a read-only probe fails for a capability required by an enabled elected job, the resident retries capability discovery after 10, 20, then at most 30 minutes, capped by the configured normal refresh interval. Missing components are excluded from this expedited retry. A successful probe restores the normal interval; election still requires a successful current capability document. An unassigned group's reason includes the affected servers, missing required capabilities, probe timestamps and available probe details. A plan reason change alone does not count as an assignment change. Scheduled jobs continue to follow their configured missed-run and dependency timeout policies.

During bounded read-only capability process and tenant-path probes, the resident periodically publishes its normal heartbeat, including its current lifecycle and job state. Probe timeouts and failed capability results remain unchanged. A heartbeat is not evidence that a cloud service is available, and the scheduler still waits for the synchronous probe pass to finish before launching other jobs.

### Pinned FreshSuccess dependencies (1.5.51)

The scheduled gate, external pipeline-dependency gate and GUI readiness use the same read-only check for `Pinned` producers under `FreshSuccess`. The producer must have exactly one explicit owner. Its shared heartbeat must be recent, running and state-persistence healthy; its latest job state must be `Success` or `CompletedWithWarnings` within the schedule-derived freshness window. Running jobs, pending retries, concurrency leases, failed/unknown/latest stale results, invalid timestamps and missing/unreadable state keep the consumer waiting. A previous receipt or cached success cannot bypass this check, including when the consumer is elected on another server. This does not change `LatestOccurrence`, elected ownership, disabled/manual-job handling or schedules. Failed pinned results wait for recovery rather than being converted into success by `ContinueOnError`.

Producer-receipt fallback accepts the legacy CMDB owner (contract 1.1, retaining compatibility with historical unversioned receipts) and `SmartInventory-SourceReceipt` contract 1.2. The existing tenant, producer, run, completeness and freshness checks remain in force. Shared receipts additionally require matching CSV hashes. A publication run-state fence, when present or required by `PublicationProtocol: 1`, must be valid and must not indicate an ongoing or unqualified canonical replacement. A collecting attempt or pre-publication failure may leave the previous completed export usable; it never resets its acquisition age. Receipt qualification here is scheduling evidence, not complete tenant coverage or report readiness.

Offline regression suites: `Tests/Test-SmartM365OrchestratorFreshReceiptOffline.ps1`, `Tests/Test-SmartM365OrchestratorPinnedDependenciesOffline.ps1` and `Tests/Test-SmartM365OrchestratorSharedDependenciesOffline.ps1`. They use synthetic temporary state only; no collector, preparation or server configuration change is required.

### Active elected dependencies under FreshSuccess (1.5.52)

A fresh success no longer releases a consumer while the same dependency is executing again. For each `Elected` dependency, the scheduled gate, the external pipeline-dependency gate and GUI readiness read its shared occurrence claims first:

- a claim `Claimed`, `Running` or `RetryScheduled` (within its safe window) whose occurrence plus `EstimatedDurationMinutes` falls at or before the consumer occurrence blocks the consumer until the dependency succeeds or finally fails: a morning producer in retry delays preparation instead of letting it read a CSV that the retry rewrites;
- a longer active run (a weekly collection, or a catch-up consumer occurrence from the previous day) blocks unless the producer run state (`SmartInventory_<script>.run.json`) declares `StagedPublication` and is not `Publishing`: a staged run leaves DATA-LAST untouched, so the last fresh success stays consistent. A script shared by several jobs cannot prove this and keeps blocking;
- a due occurrence without a claim blocks only during `ElectionClaimGraceMinutes`, and only when it was expected to finish before the consumer occurrence; afterwards it is queued (for example behind a concurrency key), skipped or blocked, and freshness applies;
- an occurrence scheduled after the consumer occurrence never blocks it.

Once the dependency is idle, `FreshSuccess` applies unchanged: a final failure today with a success yesterday within the freshness window still releases the consumer, whose own source checks remain fail-closed. `DependencyWaitTimeoutMinutes` still bounds every wait. Deploy together with the SmartM365.Core staged source publication (1.0.93): before it, a running weekly DiscoveredApps collection would hold Sunday preparation until it ends.

Offline regression suite: `Tests/Test-SmartM365OrchestratorDependencyActivityOffline.ps1`.

### Skip policy after an election rebalance (1.5.63)

When an elected job moves to this server, automatic `Skip` occurrences older than
that ownership acquisition are recorded as `Skipped`, even if the old server's
local state is not present here. A plan refresh that keeps the same owner does
not reset this boundary: normally due jobs waiting for dependencies or capacity
remain eligible. Losing ownership and acquiring it again starts a new interval.
A temporarily unreadable plan preserves the boundary and still blocks launch.

`RunOnce`, pending retries and manual Force/Pipeline requests retain their existing
behavior. Since 1.5.85, an elected maintenance catch-up checks the persisted
per-job cursors of the other servers before launch. A peer cursor covering that
occurrence advances the new owner's cursor without relaunching it, even after
occurrence claims have expired. An unreadable peer state pauses the catch-up;
an occurrence not covered by any peer remains eligible. Keep the peer state
files: if all evidence is deleted, old completed catch-ups cannot be recognized.
No running collector is
stopped. Offline regression: `Tests/Test-SmartM365OrchestratorSkipRebalanceOffline.ps1`.

### Administrator mail routing

Set `Smart365Administrators` in each tenant profile to one or more plain email
addresses separated by semicolons before deploying this version. An empty or
invalid value blocks mail rather than falling back to other recipients. This
also applies to targeted user communications: administrators receive a copy of
each message, including its individual content.
When only administrators receive an individual campaign message, the campaign
does not record the original user as emailed, so it can be sent later; optional
Teams delivery remains independent and follows its existing configuration.

The `Operations > Live` button changes the tenant's shared mail-routing state
without changing the scheduling maintenance state. Normal mode preserves the
existing recipient policy and adds administrators without duplicates. In
administrators-only mode, To contains only those addresses and Cc/Bcc are
removed. The state is revisioned and records the latest user, host and time; an
unreadable or missing initialized control blocks mail. The decision is read on
each send by processes that have loaded the new Core. Processes already running
with an older Core must finish or be restarted before relying on the restriction.
This button does not change Teams notifications or initiate any email.

### Supervision, timeout, retries

- Each tick checks running children: exit code and duration are captured on exit; `TimeoutMinutes` triggers a full process-tree kill (`taskkill /T /F`). `TimeoutMinutes` may exceed 1440 for jobs longer than 24 hours. The committed production manifest uses 1380 minutes for a daily schedule with one execution time and 8640 minutes for a weekly schedule with exactly one day and one execution time. To migrate an existing shared configuration safely, first run `Set-SmartM365-OrchestratorTimeoutPolicy.ps1 -SharedDataFolderPath <OrchestratorRoot>` for preview, then repeat with `-Execute` to create the audited version. Startup and manifest reload log a `Timeout policy audit` line with counts and mismatches from the active central manifest. Since v1.5.62, `AD-Inventory` (360 since 30/10/2026, 240 before), `M365-WorkplaceScope-Inventory` (480), `EXO-Mailboxes-Inventory` (2160) and `ExchangeOnPrem-FreeBusy-Check` (120) are intentional exceptions (`Get-SmartM365OrchestratorTimeoutPolicyExceptions` in the management module): the policy script keeps them unchanged and the audit lists them separately instead of counting them as mismatches.
- Stalled-job alert per job (orchestrator 1.5.72, GUI 1.6.19): `MaxSilentMinutes` (default 60, `0` disables) is the longest time a running job may go without any write to its job log (`Jobs\Job-<Job>_<Server>_<yyyyMMdd_HHmmss>.log`, size read through an open handle every minute). Beyond it the run is `Stalled`: one WARN log line, one email per run (kept across an orchestrator restart), a red row with `Silent (min)`, `CPU (s)` and `CPU s/min` (cumulative CPU of the launcher and its child processes, displayed only) in `Operations` > `Live` > `Running jobs`, and a Critical `Stalled job` item in the `Dashboard`. The job is **never stopped automatically**: the administrator decides with `Stop selected job`; the timeout policy is unchanged. When the log moves again an INFO line clears the state.
- Retry policy per job: `MaxRetries` / `RetryDelaySeconds`. Since orchestrator 1.5.73 (Distributed 1.1.20), the retry of an `Elected` job is re-elected: once its shared occurrence claim is `RetryScheduled`, the failing server writes an advisory offer in `<SharedData>\RetryOffers\<Job>.json`; after `RetryDelaySeconds` any other server that is free (under `MaxConcurrency`), eligible (capabilities, Graph roles, server job policy, no job-specific prerequisite block) and allowed by maintenance adopts it, and the failing server runs it itself only 120 seconds later if nobody took it. The claim is taken over by compare-and-swap (it records `HandoffFrom`), so exactly one server runs the retry; attempt number, `PipelineBatchId` (`RetryScheduled`, then the final status) and the dependency gates are unchanged. `Pending jobs` shows `planned server: to be elected` on the failing server and `planned server: <server> (taken over from <server>)` on the adopter. A job pinned by `AllowedServers` keeps its retry on its own server. A failed run with retries left is recorded as `Retried`; the final failure sends the error email.

### Results and notifications

- Inventory/report scripts must return exit code `0` when data collection and report generation completed technically, even when the business report contains Warning or Critical findings. Those findings stay visible in CSV/HTML/email severity. Non-zero exit codes are reserved for technical failures, so the orchestrator can apply retries and failure alerts consistently to every job.
- Every execution is appended to the daily tracking CSV: `JobName, ScheduledTime, StartTime, EndTime, DurationSec, ExitCode, Status (Success/Failed/TimedOut/Skipped/Retried/Interrupted), RetryCount, LogPath`.
- Every orchestrator process is registered in the tenant-wide `Orchestrator_Runs.csv`: run ID, tenant, local/UTC start and end times, duration, server, Windows user, PID, script/PowerShell versions, mode, connection flag, status, exit code, stop reason and sanitized error. Rows start as `Running` and are finalized as `Success`, `Failed` or `Rejected`.
- On a later start, an unfinished `Running` row for the same server is changed to `Interrupted` when its recorded PID and start time no longer match a live PowerShell process. The shared CSV is rewritten atomically under `Orchestrator_Runs.lock`; it has no automatic retention.
- Emails use the shared `SmartM365.Core` mail helper (`Send-SmartM365Mail`), so the orchestrator follows the same `SendMailMode` behavior as inventory scripts: `Graph`, `SMTP`, or `Both`. With an empty `SmtpServer`, Graph is the default. HTML branding and saved mail copies are handled by the shared mail layer.
  - `JobMailMode`: `Always` (email for every final job completion), `OnError` (final failures only, default), `Never` (no job emails). This remains a dedicated notification policy key; `SendMailMode` controls only the transport.
  - Optional daily HTML summary (`SendDailySummaryEmail` + `DailySummaryTime`) with separate color-coded execution tables for the last 24 hours and 7 days (inline styles, no external CSS).
  - A fatal error email is sent if the orchestrator itself crashes (also on an invalid manifest at startup), independent of `JobMailMode`.
  - Mail is disabled only when required values for the selected transport are missing, for example `From`, recipient, Graph app auth for Graph mode, or `SmtpServer` for SMTP mode.

## Jobs manifest schema (`Orchestrator-Jobs.json`)

`Maintenance-ServerDataCleanup` requires its terminal `Execute completed; FailedActions=0`
evidence as well as a zero exit code. The orchestrator supplies this default for existing
shared manifests that omit `RequiredLogPatterns`; an explicit setting in the shared manifest
continues to override it and must be reviewed separately. Preview never emits that evidence.

```json
{
  "Jobs": [
    {
      "Name": "EXO-Mailboxes-Inventory",
      "ScriptPath": "ExchangeInventory\\Mailboxes\\SmartM365-EXO-Mailboxes-Inventory.ps1",
      "Arguments": "-IncludeStats -ForceLiveStats",
      "Enabled": false,
      "Group": "Exchange",
      "DependsOn": [],
      "TimeoutMinutes": 480,
      "MaxRetries": 1,
      "RetryDelaySeconds": 600,
      "ContinueOnError": false,
      "AssignmentMode": "Elected",
      "AllowedServers": [],
      "RequiredCapabilities": ["SharedRuntime", "EXO", "Graph"],
      "RequiredGraphAppRoles": ["User.Read.All"],
      "EstimatedDurationMinutes": 60,
      "Schedule": {
        "Type": "Daily",
        "Times": ["01:00"],
        "MissedRunPolicy": "RunOnce"
      }
    }
  ]
}
```

| Field | Description |
| --- | --- |
| `Name` | Unique job name (letters, digits, `.`, `_`, `-`). Used for state, logs and CSV. |
| `ScriptPath` | Script path relative to the SmartInventory root (the parent folder of `Orchestrator`). This remains the canonical inventory script used for validation and Authenticode checks. A relative path may point to a sibling project of the same checkout, for example `..\..\SmartFinOps\SmartFinOps-Workplace-Valuation.ps1` (doubled backslashes in JSON); such a script must accept `-Tenant`, return 0/3/1 and write one of the default success-evidence lines (for example `Starting <name> v<version>`) to its output. |
| `LauncherPath` | Deprecated, accepted for one more version with a warning in the job and orchestrator logs. Ignored when the catalog definition of the job declares `Runtime` or `Execution`: the job then runs through `SmartM365.Inventory.Launch.psm1` (see the SmartInventory README). Otherwise the orchestrator verifies `ScriptPath` but launches the `.cmd` instead. This is intended for AD/on-prem Exchange jobs that need local cache/unblock/bootstrap behavior. `{{Tenant}}` resolves to the profile selector (for example `prod`); `{{TenantKey}}` resolves to the effective tenant key (for example `example-prod`). Centralized launchers default to `prod` for manual use; the orchestrator passes its own tenant through an isolated child-process environment variable. |
| `Arguments` | Extra arguments appended verbatim to the child command line. `{{Tenant}}` resolves to the profile selector and `{{TenantKey}}` to the effective tenant key. For direct `ScriptPath` launches, `-Tenant <tenant>` is appended by the orchestrator. `-Connect` is appended only when the target script declares that parameter; do not repeat either argument. For `LauncherPath` launches, the launcher owns tenant/connect handling, so the orchestrator does not append them. |
| `Execution` | Runtime manifest: only `Execution.Mode` (`Direct`, `LocalCache` or `Auto`) is read; it overrides the catalog mode of an on-premises job. The GUI writes it (`Operations` > `Jobs`). |
| `Enabled` | `false` by default; only enabled jobs are scheduled. |
| `Group` | Logical group (AD, Exchange, M365, Intune); informational. |
| `DependsOn` | List of job names that must complete first (cycle-checked at load). |
| `ConcurrencyKey` | Cluster-wide mutual-exclusion key. Defaults to the job name; jobs with the same explicit value are serialized across all servers. |
| `AssignmentMode` | `Elected`, `Pinned` or `Manual`. Missing keeps the pre-1.4 legacy allowlist behavior. |
| `AllowedServers` | Used by `Pinned` and legacy entries. `Pinned` requires exactly one server. Ignored for `Elected`. |
| `RequiredCapabilities` | Election gates: `SharedRuntime`, `Graph`, `EXO`, `AD`, `ExchangeOnPrem`, `SharePointOnPrem`, `TeamsPowerShell`, `Adaxes`, `Python`. There is intentionally no standalone Intune capability; Intune jobs use Graph. |
| `RequiredGraphAppRoles` | Exact Microsoft Graph application roles required by the job. Valid only when `Graph` is required. |
| `EstimatedDurationMinutes` | Positive fallback used by the planner when successful duration history is unavailable. Default 5. |
| `RequiredPaths` | Optional extra folders or files checked before each launch on this server (v1.5.54). A string is a folder checked `ReadWrite`; an object is `{ "Path": "...", "Access": "Read" or "ReadWrite", "PathType": "Container" or "Leaf" }`. Tokens such as `{{LatestCsvFolderPath}}` and relative paths (from the SmartInventory folder) are resolved like job paths. |
| `PowerShellEdition` | `PowerShell7` (default, `pwsh`) or `WindowsPowerShell` (`powershell.exe` 5.1, required for Exchange on-premises scripts). |
| `TimeoutMinutes` | Process-tree kill after this duration (0 disables; may exceed 1440). Default 240. |
| `MaxRetries` / `RetryDelaySeconds` | Retry policy after Failed/TimedOut/Interrupted. Defaults 0 / 300. |
| `ContinueOnError` | When `false` and the job finally fails, dependents due at the same occurrence are marked `BlockedDependencyFailed`. Default `true`. |
| `DependencyWaitTimeoutMinutes` | Optional per-job maximum dependency wait. `0` inherits the orchestrator default. When exceeded, the occurrence is marked `BlockedDependencyTimeout`. |
| `DependencyMode` | `LatestOccurrence` (default): each dependency's latest scheduled occurrence must have succeeded, or a later completed manual recovery run must have succeeded, and the dependency must not still be running. `FreshSuccess` (v1.5.45): an elected dependency is satisfied by a recent `Success` or `CompletedWithWarnings` claim, or by a recent complete producer receipt for that exact job and tenant. For elected producers, a newer running or failed occurrence does not erase a fresh success; stale or partial results do not qualify. Pinned producers instead require a healthy owner heartbeat and a recent successful latest job state, with no active run, retry or concurrency lease (see Pinned FreshSuccess dependencies). Used by `WorkplaceEvidence-Prepare`. |
| `LatestOccurrenceDependencies` | Optional subset of `DependsOn` that requires `LatestOccurrence` even when the job defaults to `FreshSuccess`. Prepare uses this only for `M365-Licences-Inventory`; other producers keep their existing freshness windows. Unknown or duplicate names are rejected. |
| `DependencyMaxAgeHours` | `FreshSuccess` only. `0` (default) = automatic: longest gap between two scheduled occurrences of the dependency plus 2 hours (about 3 h hourly, 26 h once daily, 170 h once weekly). A positive value is a floor (v1.5.34): each dependency uses the larger of the automatic age and this value, so a weekly dependency is never made stale by it. `WorkplaceEvidence-Prepare` uses `48` and depends on `EXO-Mailboxes-Inventory-Fast` rather than the LiveStats job, which runs 15-20 hours and does not succeed every day; mailbox and archive sizes then come from the latest LiveStats statistics snapshot reused by the Fast run. An external collector run is counted only when its `DATA-LAST/SmartInventory_<script>.current.json.txt` receipt identifies the exact job script and tenant, reports a complete non-partial success, and its listed CSV files are present. |
| `Schedule.Type` | `Daily` or `Weekly`. |
| `Schedule.Times` | One or several `"HH:mm"` values (multiple values cover the several-times-per-day case). |
| `Schedule.DaysOfWeek` | Weekly only: `["Sunday", ...]`. |
| `Schedule.MissedRunPolicy` | `RunOnce` (default) or `Skip`. |

The manifest is hot reloaded at every tick when its file changes; an invalid manifest is rejected with an error email and the last valid version stays in effect (no orchestrator restart needed to change the planning). At startup, jobs newly introduced by the committed template are appended to an existing runtime manifest by name. Existing job definitions are never overwritten, so local Enabled flags, schedules and other operational overrides remain authoritative.

The committed template mirrors the validated operational Enabled flags and schedules. Scheduled jobs use `AssignmentMode = "Elected"`; Exchange on-premises jobs require `AD` plus `ExchangeOnPrem`, so they naturally elect only a server that passes both probes. `M365-PowerBIFabricActivity-Inventory` remains disabled with `AssignmentMode = "Manual"` as requested. `SharePointOnPrem-Infrastructure-Inventory` and `SharePointOnPrem-Content-Inventory` (v1.5.58 template, SharePoint Server 2016/2019 collectors under `SharePointInventory\OnPremises`) are added as `AssignmentMode = "Manual"` for now, with no `DependsOn` and no `ConcurrencyKey`: Windows PowerShell, `RequiredCapabilities = SharePointOnPrem, SharedRuntime`, `MaxRetries = 0`, timeouts 120 and 780 minutes (Content keeps its own 720-minute `-GlobalTimeoutMinutes`). The first resident started on 1.5.58 appends them to the shared configuration (a resident still on 1.5.57 logs `Jobs manifest reload rejected` and keeps its previous manifest until its own automatic recycle); they are never scheduled or elected and run only through `-Force <JobName>`, which is refused on any server whose effective capabilities lack `SharePointOnPrem` (run Infrastructure before Content so the combined email includes both). Their placeholder daily times (06:00, 06:30) apply only if they are later switched to `Elected`.

Template schedule (current committed template, see also `DAILY-SCHEDULE.md`):

- Night mailbox/licensing chain (2026-10-27): AD and active users start the Fast EXO chain as before. Permissions waits for Fast. Licences is due at 04:45 (not 00:15), and waits for the latest occurrences of Fast, `M365-Usage-Inventory` (04:45) and `Intune-Devices-Inventory` (00:35). Scheduling Licences before Usage would allow yesterday's occurrence, so both the schedule and dependency list must be installed together. Existing retries and wait timeouts are retained. Prepare remains due at 07:45 with `FreshSuccess` (48 h) for other dependencies, but requires the latest Licences occurrence through `LatestOccurrenceDependencies`. A failed/incomplete daily Licences run cannot be replaced by yesterday's success. Direct/forced runs can bypass scheduler dependencies; frozen-source qualification in Prepare remains authoritative. This repository template is not an applied change to shared configuration.
- `AD-Inventory` and `M365-WorkplaceScope-Inventory` share the `AD-WorkplaceScope` concurrency key, so these two memory-heavy collections never run at the same time in the cluster. WorkplaceScope starts at 18:00 with a 480-minute timeout and normally ends before AD starts at 00:10; AD has a 360-minute timeout, an intentional exception that the timeout-policy script and audit leave unchanged. When WorkplaceScope is `Pinned`, its `FreshSuccess` gate waits while any job holds that key, so `WorkplaceEvidence-Prepare` also waits for a running AD.
- `LatestOccurrence` dependencies (1.5.38): when the latest scheduled occurrence of an elected dependency has no claim because the overlap guard skipped it, the run that was in progress covers it if its claim was created before the occurrence time and succeeded after it. Before, dependents waited for the next occurrence (for example AD at 08:00 after a skipped 00:00).
- `LatestOccurrence` dependencies (1.5.46): a completed manual Pipeline recovery whose claim was created after the latest scheduled occurrence also covers it. A still-running or failed recovery does not release dependents. The most recent later recovery claim is checked, and an active concurrency lease still blocks the consumer. Pending-job details list the dependencies currently holding the job.
- 1.5.47 compares a later claim with its filename at millisecond precision. The JSON retains finer ticks than the filename, so comparing full timestamps caused a fatal error during dependency checks.
- GUI 1.3.8 reloads History when the tab opens, while it is visible during auto-refresh, and when Refresh is pressed. Filters remain in effect, so completed runs appear without reopening the GUI.
- Single daily cycle: identity, device and licence producers collect once overnight, with no daytime repeat. `M365-SyncHealth-Inventory` runs every two hours at minute 20 and `EXO-MigrationJobs-Inventory` at 06:00, 12:00 and 18:00, both with `MissedRunPolicy = Skip`.
- `EXO-Mailboxes-Inventory` (full, with statistics, 18 to 22 hours) runs weekly on Saturday at 06:00 with a 2160-minute (36-hour) timeout, after AD, active users and the same Saturday's `EXO-Mailboxes-Inventory-Fast` (`LatestOccurrence`, 1080-minute wait). Fast is due daily at 00:15 in the night chain above; both share the `EXOMailboxes` key, so only a full run overrunning into Sunday delays the Sunday Fast (and its permissions and licences dependents). Since EXO mailbox inventory 1.29, live statistics are collected by persistent parallel workers (`StatsParallelThrottle` in the script local configuration, default 4; `1` restores the former sequential collection, which took 18 to 21 hours). `EXO-Mailboxes-CalendarPermissions` (7 to 8 hours) runs on Tuesday and Thursday at 20:00. `ExchangeOnPrem-Mailboxes-CalendarPermissions` (about 5 minutes) runs on Monday, Wednesday and Friday at 04:00, behind the other Exchange 2016 jobs.
- The Exchange on-premises jobs share the `ExchangeOnPremServer` concurrency key, so they run one after another on the Exchange server without coupling their results. The former `Exchange2016-Local-Mailboxes-Fast` job ran the same script with the same arguments 30 minutes after the full job and was removed.
- The template runs `ExchangeOnPrem-Infrastructure-Inventory` and `ExchangeOnPrem-ProxyAddresses-Check` at 00:00 and `ExchangeOnPrem-Local-Mailboxes-Inventory` at 00:35, after a fresh ProxyAddresses check (`FreshSuccess`); the shared concurrency key prevents overlap. The mailbox summary email includes only a same-day completed ProxyAddresses audit whose current check and summary CSVs match its source receipt; otherwise it states that proxy evidence is unavailable. Existing shared schedules must be published separately because template changes do not overwrite existing jobs.
- Daily at 03:30 to 04:00: Teams (03:30), SharePoint Online (03:45, after Teams with `LatestOccurrence`) and Autopilot (04:00). `Intune-DiscoveredApps-Inventory` runs daily at 18:15, serialized with preparation (`ConcurrencyKey = WorkplaceEvidence-Prepare`, so a late or manual preparation never reads relations being republished; a full Graph fallback holds the next 07:45 preparation until it ends), with `-DeviceDetailMode All -FreshDeviceDetails` (complete fresh application relations, no cache reuse); relations come from the Intune AppInvRawData export checked against a Graph sample (`RelationSource = Export` in the collector local configuration, about 15 to 40 minutes), and any gap falls back to the full Graph method (about 18 hours, inside the 1380-minute timeout). Since collector 1.43, an export key absent from the Graph catalog listing no longer forces that fallback: Graph resolves every such key, drops it on 404 and, on 200, adds the application to the catalog only when its device set equals Graph exactly (the listing had missed it through paging drift or a newly published app).
- `SmartFinOps-Workplace-Valuation` then `SmartFinOps-Workplace-Report` (group `FinOps`) are due daily at 05:45 and run from the sibling `SmartFinOps` project. Valuation depends on Licences, LicensePricing, AD and active users with `LatestOccurrence`, so it never values the previous day's Licences report; it waits for Licences (usually finished before 05:45 on weekdays, later only when Fast is late) with `DependencyWaitTimeoutMinutes = 1080`, and the report waits for Valuation. Both share the `SmartFinOps-Workplace` concurrency key and require `Graph` (`Sites.Selected`, for the SharePoint mirror of their outputs) and `SharedRuntime`; they write into the SmartM365 data tree of the profile (`DATA-LAST`, `DATA-ALL\FinOps\Workplace`, `LOG-ALL`).
- Timeouts follow the timeout policy (1380 minutes for one daily time, 8640 for one weekly day and time, except the four intentional exceptions above); jobs with several daily occurrences use a timeout below their shortest interval.

The full job can declare `DependsOn` on its fast prerequisite when a quick CSV must be published first; dependent jobs are marked `BlockedDependencyFailed` or `BlockedDependencyTimeout` instead of silently waiting forever. Fast jobs should use `ContinueOnError=false` when downstream jobs depend on their outputs. Before enabling a job, make sure its own runtime `.local.json` exists next to the target script (the child runs unattended; app-only auth must be configured).

### Launch catalog fields

`Orchestrator-Jobs.json.template` is also the launch catalog read by `SmartM365.Inventory.Launch.psm1`, `SmartInventory.cmd` and the GUI. Its launch fields are read from the committed template, because the template merge does not add new keys to existing jobs of the shared manifest; the shared manifest only overrides `Arguments` and `Execution.Mode`.

| Field | Description |
| --- | --- |
| `Runtime` | `PowerShell7` or `WindowsPowerShell`; defaults to `PowerShellEdition`. Declaring it (or `Execution`) makes the orchestrator use the catalog engine. |
| `Execution` | `{ "Mode": optional, "CacheName": "...", "Include": [...] }`: the entry may run from a local cache. `CacheName` is the folder under the cache roots; `Include` lists extra files or folders (relative to SmartM365) copied and checked before and after the copy. Without `Execution`, the entry always runs `Direct`. Since 2026-11-18 the on-premises jobs of the template declare `"Mode": "Auto"` (the manual `Launches` entries keep `OnPremExecutionMode`); `Auto` runs `Direct` when the computer sees the share in the Intranet or Trusted zone, `LocalCache` otherwise. |
| `LaunchArguments` | Jobs only: fixed arguments that the former launcher added before the job `Arguments` (for example `-IncludeADPermission`). |
| `WorkingDirectory` | Current directory of the script, relative to SmartInventory (replaces `pushd`). |
| `Interactive` | The entry needs a user console (interactive sign-in or prompts); it is refused unattended. |
| `RequiresConfirmation` | The user must type `WRITE` before the script starts; refused unattended. |
| `Detached` | Manual window applications only (`Orchestrator-GUI`): the script starts with a hidden console and `SmartInventory.cmd` returns at once, so its cmd window closes; a startup failure is shown in a message box (`SMARTM365_GUI_DETACHED=1`). |
| `Tokens` | `{ "Name": { "Value": "...", "MustExist": true } }`, used as `{{Name}}` in `Arguments`; `{{ScriptDirectory}}`, `{{SmartInventoryRoot}}` and `{{Tenant}}` are built in. |
| `PassTenant` | `false` when the script asks for its tenant itself; otherwise `-Tenant` is passed when the script declares it. |
| `LegacyLaunchers` | Former `.cmd` files that this entry replaces; their one-line aliases are generated from it. |
| `RenamedJobs` / `RenamedGroups` | Top level of the template, not per entry: former job and group names (see Job renames). |
| `Group` | Also on manual entries: domain of the `SmartInventory.cmd` menu (Active Directory, Exchange Online, Exchange (on-premises), Intune, Microsoft 365, SharePoint on-premises, Workplace Evidence, SmartFinOps, Orchestrator). |
| `Advanced` | Manual entries only: `true` for a rarely used tool (migration, repair, diagnostic, setup); the menu lists it only after `A`, its name always works. |
| `HideInGui` | Manual entries only: `true` keeps the entry out of the GUI `Manual launches` list (the orchestrator entries, already offered as buttons, and the installers; `Orchestrator-ServerAcceptance` stays visible); it stays in the `SmartInventory.cmd` menu and command line. |

The `Launches` array holds the manual entries (`"Manual": true`): same fields, never scheduled, requested or loaded by the orchestrator. `New-SmartM365-OrchestratorJobLaunchers.ps1 -Check` validates both arrays (scripts, parameters by AST, execution, includes, tokens).

## State file schema (`Orchestrator-State.json`)

```json
{
  "SchemaVersion": 1,
  "UpdatedUtc": "2026-07-11T06:00:00.000Z",
  "LastDailySummaryDate": "2026-07-11",
  "Jobs": {
    "EXO-Mailboxes-Inventory": {
      "LastScheduledOccurrence": "2026-07-11T01:00:00.0000000+02:00",
      "LastRunStart": "2026-07-11T01:00:05.0000000+02:00",
      "LastRunEnd": "2026-07-11T02:10:44.0000000+02:00",
      "LastStatus": "Success",
      "LastExitCode": 0,
      "RetryCount": 0,
      "Running": null,
      "PendingRetry": null
    }
  }
}
```

- `Running` (while a job is in progress): `Pid`, `StartTime`, `ScheduledOccurrence`, `LogPath`, `Attempt`, `TimeoutMinutes`, `ClaimPath`, `ConcurrencyLeasePath`, `ConcurrencyLeaseId`. This is what re-adoption uses after a recycle/reboot/crash. Optional `TimeoutRequested=true` records that termination was requested; absent means false for older state records.
- `PendingRetry`: `NotBefore`, `Attempt`, `ScheduledOccurrence`.
- The file is written atomically (unique temp file + SMB-compatible forced rename) after every mutation. Rename collisions are retried with exponential backoff and jitter for `AtomicWriteRetrySeconds` (default 30). If retries are exhausted, the process remains resident and pauses new launches until persistence recovers. An already executed occurrence is never relaunched; a missed occurrence follows `MissedRunPolicy`; a still-running job is re-adopted.

## Timeout supervision and recovery

A timeout requests process-tree termination; it does not itself confirm exit.
Until the supervised process is confirmed exited, the job remains in `Running`,
continues to occupy its concurrency slot, and keeps blocking the same job and
other jobs with the same `ConcurrencyKey`. No terminal job-run row, lease release
or failure retry is produced during this pending termination. Process inspection
or wait failures also retain supervision. The kill request is retried on later
ticks when the process can be inspected.

Timeout intent is saved before termination. If state persistence is unavailable,
termination is deferred until persistence recovers. The existing concurrency
lease is refreshed beyond the current supervision time by at least
`ElectionClaimGraceMinutes` (minimum one minute), even after the original deadline.
Re-adoption uses a future lease deadline and restores timeout intent. A later
exit code zero, or an increased configured timeout, cannot convert a previously
requested timeout to success. Once exit is confirmed, existing `TimedOut`, retry,
CSV, dependency and notification rules apply. A missing process on restart with
saved timeout intent is finalized as `TimedOut`; older records retain the existing
`Interrupted` behavior.

This protection requires accessible state/lease storage and continued supervision.
It does not fence a partitioned or stopped server, prove that a launcher left no
detached descendants, or qualify actual Windows process permissions and SMB
behavior. Initial process identity uncertainty is handled by the follow-up correction
described below. Focused synthetic regression evidence is retained outside the
public repository. No new tenant permission or configuration key is needed.


## Re-adoption and resident lock safety

Version 1.5.12 distinguishes a confirmed missing/mismatching PID from an
inaccessible process identity. Failed PID lookup, unavailable process name or
start time leaves the saved Running record intact. The job still occupies its
local concurrency slot, blocks overlapping work and refreshes its existing
concurrency lease when available. Identity inspection is retried on later ticks;
no process kill, final result or retry is triggered while identity is uncertain.
The heartbeat retains the recorded PID. Once inspection succeeds, normal
supervision resumes; confirmed disappearance keeps the existing Interrupted or
previously requested TimedOut outcome.

Resident lock acquisition uses an additional Orchestrator.lock.guard file with an
exclusive file handle held for the resident lifetime. The original JSON lock
remains readable, with the same fields; its open handle prevents replacement
while owned. A contender cannot recover a stale lock while another current
instance is acquiring it. Normal exit removes the JSON payload while still
holding the guard, then closes the guard handle. The empty guard file persists
and must not be deleted as routine stale-file cleanup: its open handle, not its
presence or age, determines ownership. Process termination releases OS handles.

Malformed lock contents or an inaccessible incumbent are left unchanged and
acquisition is refused (existing exit code 3). Inspect ownership and storage
permissions before repairing corrupt state; never remove a live lock to bypass
the guard. A valid legacy lock is still checked before acquisition. The guarantee
requires consistent deployment and filesystem handle-sharing semantics; SMB
disconnects, mixed versions and lost handles are not production-qualified.
No tenant API permissions or CSV schemas change.

## Configuration (`SmartM365-Inventory-Orchestrator.local.json`)

Created from the committed template at first run. Keys follow the SmartM365 pattern: `__USE_GLOBAL__` inherits from `SmartM365.global.local.json`, and `{{DataAllRootPath}}`-style tokens are resolved through the tenant context.

Orchestrator-specific keys: `JobMailMode` (Always/OnError/Never), `SendMailMode` (Graph/SMTP/Both, inherits global by default), `SmtpPort`, `UseIntegratedAuth`, `UseSsl`, `RelayIp` (pin the SMTP endpoint IPv4), `SendDailySummaryEmail`, `DailySummaryTime`, `AllowedServers` (legacy/default allowlist), `DistributedSchedulingEnabled`, `CapabilityProbeMode`, `CapabilityProbeTimeoutSeconds`, `CapabilityRefreshMinutes`, `CapabilityMaxAgeMinutes`, `ElectionPlanRefreshSeconds`, `ElectionClaimGraceMinutes`, `ElectionHistoryDays`, `ElectionClaimRetentionDays`, `ElectionClaimRetentionMaxSecondsPerRun`, `ElectionWeight`, `ElectionWeightsByServer`, `ServerJobPolicies`, `ExchangeOnlineOrganization`, `MaxConcurrency`, `MaxConcurrencyByServer`, `MaxLifetimeHours`, `AtomicWriteRetrySeconds`, `TickSeconds`, `AutoRecycleOnRuntimeUpdate`, `RuntimeUpdateCheckIntervalSeconds`, `RuntimeUpdateStableChecks`, `RuntimeUpdateCooldownMinutes`, `MonitorCoreModuleVersion`, `SendRuntimeUpdateEmail`, `DependencyWaitLogIntervalMinutes`, `DependencyWaitTimeoutMinutes`, `LaunchPrerequisiteChecksEnabled`, `PrerequisiteCacheMinutes`, `PrerequisitePathTimeoutSeconds`, `PrerequisiteAlertRepeatHours`, `CertificateExpiryWarningDays`, `OrchestratorRunsCsvLockTimeoutSeconds`, `OrchestratorHeartbeatLogIntervalMinutes`, `OrchestratorSharePointUploadIntervalMinutes`, `AuthenticodeValidationEnabled`, `AuthenticodeValidationMode`, `AuthenticodeAllowedThumbprints`, `AuthenticodeCheckCoreModule`, `AuthenticodeCheckWindowsPowerShellModule`, `OrchestratorDataFolderPath`, `OrchestratorLogFolderPath`, `OrchestratorLogRetentionDays`, `JobLogRetentionDays`, `JobRunsCsvRetentionDays`, `OrchestratorTranscriptEnabled`, `OrchestratorTranscriptRetentionDays`, `PipelineRunArchiveDays`, `PipelineRunArchiveRetentionDays`, `MailHtmlCopyRetentionHours`.

## Parameters

| Parameter | Description |
| --- | --- |
| `-Tenant <profile>` | Tenant profile key (default `test`). Also appended to every job command line. |
| `-Connect` | Passed through only to direct target scripts that declare a `Connect` parameter; ignored for unsupported scripts and launcher-based jobs. |
| `-DryRun` | Print the next-24h planning per job (plus pending catch-ups), launch nothing, exit. |
| `-Once` | Run a single tick then exit (tests). Launched children keep running detached. |
| `-Force <names>` | Launch the listed jobs immediately even if not due. This is the only scheduler entry point for `Manual` jobs. It still honors ownership for elected jobs, atomic claims, overlap and concurrency; it bypasses schedule and dependency gates. |
| `-Only <names>` / `-Skip <names>` | Restrict/exclude jobs from launching. |
| `-MaxConcurrency <int>` / `-MaxLifetimeHours <int>` | Override the configured values. |
| `-JobsManifestPath <path>` / `-StatePath <path>` | Override default file locations. |
| `-Stop` | Writes a manual stop request for the current tenant and waits for the live instance to exit cleanly. Does not kill detached running jobs. |
| `-StopTimeoutSeconds <int>` | Maximum wait for `-Stop` before returning exit code 1. Default 180 seconds. |
| `-SendExecutionSummary` | Sends an all-server consolidated execution overview followed by the 24-hour and 7-day detailed tables, then exits without acquiring the resident lock or launching inventory jobs. |

## Exit codes

| Code | Meaning |
| --- | --- |
| 0 | Normal end: lifetime recycle, `-DryRun`, `-Once`, task stop, or execution summary sent successfully. |
| 1 | Unexpected fatal error, or manual execution-summary email could not be sent. |
| 2 | Configuration or jobs-manifest error at startup. |
| 3 | Resident lock held, inaccessible or not safely recoverable. |

## Task Scheduler configuration

### Automated installation

The installer can be started from a standard PowerShell session and requests UAC elevation automatically. It securely prompts for the dedicated service-account password; the password is never accepted as a command-line parameter. `SYSTEM` and `LocalSystem` are explicitly refused because a privileged task must not launch repository files that could be modified by non-administrators.

For interactive setup, run the manual catalog entry below. The PowerShell installer itself requests UAC elevation, prompts for install/uninstall and the profile key (default `prod`), validates the service account, and asks whether the task should start immediately. Profile keys contain 1–64 letters, digits, underscores or hyphens and start with a letter or digit. It runs under Windows PowerShell 5.1 in `Direct` mode and asks for its tenant itself (`PassTenant: false`). `SmartInventory.cmd` starts from a UNC share without `pushd`.

```text
.\SmartM365\SmartInventory\SmartInventory.cmd Orchestrator-ScheduledTask-Installer
```

The installation also creates the Start menu shortcut `WorkplaceCloudHub\SmartM365 Orchestrator - <Tenant>`: PowerShell 7 hidden (`-WindowStyle Hidden`, started minimized), so the GUI opens without a console window. Uninstalling removes it.

For guided removal on the local server, run `Launchers\Orchestrator\Start-SmartM365-Inventory-OrchestratorScheduledTask-Uninstaller.cmd` from the SmartInventory folder. Select the profile and confirm: it disables the matching tasks, requests a clean local orchestrator stop, then removes the tasks and GUI shortcuts. If the stop fails, removal is cancelled and any disabled tasks stay disabled. Remove the server separately from the cluster configuration after confirming the stop.

Running the PowerShell installer directly without parameters opens the same guided workflow. Supplying parameters keeps it suitable for repeatable administration and deployment automation.

```powershell
.\SmartM365\SmartInventory\Orchestrator\Install-SmartM365-Inventory-OrchestratorScheduledTask.ps1 `
    -Tenant prod `
    -ServiceAccount 'CONTOSO\svc-smartm365' `
    -StartNow
```

The default registered task path is `\WCH\SmartM365 Inventory Orchestrator - <Tenant>`. Use `-TaskName` to override the task name. The installer creates the `WCH` Task Scheduler folder when needed, verifies administrator rights, PowerShell 7, the orchestrator, the jobs/config templates, and the SmartM365 tenant-context helper before registration. After successful registration, it removes an exact-name legacy copy from the Task Scheduler root; uninstall checks both `\WCH\` and the legacy root.

The installed task:

- directly runs `pwsh.exe -File SmartM365-Inventory-Orchestrator.ps1 -Tenant <profile> -Connect`;
- is stored in the `\WCH\` Task Scheduler folder;
- starts five minutes after server startup;
- starts daily at midnight and repeats every five minutes for one day;
- ignores a new start while an instance is already running;
- starts as soon as possible after a missed trigger;
- retries three times, one minute apart, after a failed task start;
- has no Task Scheduler execution time limit because the orchestrator manages its own lifetime.

To remove the task (no credential prompt):

```powershell
.\SmartM365\SmartInventory\Orchestrator\Install-SmartM365-Inventory-OrchestratorScheduledTask.ps1 `
    -Tenant prod `
    -Uninstall
```

The service account must already have the local/domain rights and file/certificate access required by the enabled inventory jobs. Restrict write access to the repository checkout and orchestrator files to trusted administrators and the deployment process.

### Manual configuration

Create ONE task per tenant under the `\WCH\` Task Scheduler folder. Configure it to run `pwsh.exe -File SmartM365-Inventory-Orchestrator.ps1 -Tenant <profile> -Connect`, matching the action created by the installer:

- General: dedicated service account with "Log on as a batch job", "Run whether user is logged on or not", "Run with highest privileges" if the inventory scripts need it. The account needs write access to the SmartM365 `Data` folders and the certificate/private key used by app-only auth.
- Triggers:
  - "At startup" (delay 5 minutes recommended).
  - Daily at a fixed time (for example 05:55). Recommended: set the daily trigger to "Repeat task every 5 minutes for a duration of 1 day". Combined with "Do not start a new instance", the repetition is ignored while the resident instance is alive and simply relaunches the orchestrator shortly after its 24h recycle exit, whatever time the previous instance started.
- Settings:
  - "Run task as soon as possible after a scheduled start is missed": enabled.
  - "If the task fails, restart every: 1 minute", up to 3 times (covers crashes; a normal recycle exits 0 and is restarted by the trigger repetition).
  - "If the running task does not end when requested, force it to stop": optional; stopping the orchestrator never kills running jobs (they are detached and re-adopted at the next start).
  - "Do not start a new instance" (the internal lock file also enforces this).
  - Disable "Stop the task if it runs longer than": the orchestrator bounds its own lifetime with `MaxLifetimeHours`.

## Automatic runtime update recycle

With `AutoRecycleOnRuntimeUpdate=true`, the resident process checks its own script version and, when `MonitorCoreModuleVersion=true`, the `SmartM365.Core` manifest version. The default check interval is 60 seconds. A higher semantic version must remain byte-for-byte stable for two consecutive checks and pass PowerShell parser plus Authenticode signer validation before a recycle is accepted. When `SendRuntimeUpdateEmail=true` (default), the server that accepts the candidate sends one HTML notification with the old/new versions, validation result, server, tenant and recycle action.

A valid update stops the launch phase immediately, saves state, finalizes lifecycle tracking and SharePoint uploads, releases the lock, and exits with code 0 and `StopReason=RuntimeUpdate`. Detached inventory jobs keep running and are re-adopted by the next instance. The five-minute repeating Task Scheduler trigger starts the new version within five minutes; `IgnoreNew` prevents a concurrent instance while the resident process is healthy.

A lower version, changed content without a version increase, parser failure, or invalid/unapproved signature is logged as a warning and does not recycle the process. `RuntimeUpdateCooldownMinutes` throttles repeated warnings for the same rejected candidate. Existing scheduled tasks must be re-registered once with installer v1.1.4 or updated manually to use the five-minute repetition interval.

## Clean stop and restart

To make the scheduled task pick up a newly deployed orchestrator version, request a clean stop instead of killing `pwsh.exe` directly:

```text
.\SmartM365\SmartInventory\SmartInventory.cmd Orchestrator-Stop
```

The entry calls `SmartM365-Inventory-Orchestrator.ps1 -Tenant <tenant> -Stop -StopTimeoutSeconds 180` (the GUI `Stop` button runs the same command). The running instance consumes `Orchestrator-StopRequested.json` on its next tick, stops launching new jobs, saves state, releases the lock, finalizes lifecycle tracking and performs the final SharePoint upload. Detached inventory jobs are not killed; the next orchestrator instance re-adopts them from state.

A stop request left behind for an earlier instance whose exact process (PID and start time) no longer runs on the server can never be consumed. Since v1.5.57 the stop command retires it through the JSON transport, logs its original requester and date, then writes the new request. A pending request for a live process, or one without a target, is still preserved for review and the stop command fails.

If no live orchestrator lock is found, the stop command removes any stale stop request, checks for orphaned orchestrator PowerShell processes, and stops the scheduled task when Task Scheduler is still running without a valid orchestrator lock. This clears stuck `Running` task instances that would otherwise refuse the next scheduled start.

To stop the resident instance and immediately start the registered scheduled task again, use:

```text
.\SmartM365\SmartInventory\SmartInventory.cmd Orchestrator-Restart
```

The restart does not start the orchestrator directly. It first calls the same clean stop workflow, verifies that the scheduled task is no longer running, then calls `Start-ScheduledTask` for `\WCH\SmartM365 Inventory Orchestrator - prod`. This keeps the restart under the registered service account, task folder, triggers and task security settings.

For the three-server production cluster, deploy the script and the same local capacity map everywhere, then restart one server at a time. Wait until its heartbeat is fresh and the startup log shows the expected `MaxConcurrency`, `atomicWriteRetrySeconds` and zero timeout-policy mismatches before restarting the next server.

## Manual execution-summary email

Run the manual entry (or the GUI `Send summary` button) to send an immediate summary without stopping or duplicating the resident orchestrator:

```text
.\SmartM365\SmartInventory\SmartInventory.cmd Orchestrator-SendSummary
```

The entry calls `SmartM365-Inventory-Orchestrator.ps1 -Tenant <tenant> -SendExecutionSummary`. This one-shot mode enumerates every `<Server>\JobRuns` folder under the tenant's shared orchestrator data root and reads the per-server `Orchestrator_JobRuns_<yyyyMMdd>.csv` files. It sends a consolidated table with one row per job observed across all servers during the last 7 days and a `Server(s)` column, then detailed 24-hour and 7-day tables with a `Server` column on every execution. Counts include retries and skipped attempts across all servers. It does not load the jobs manifest, acquire the resident lock, launch jobs, stop jobs, install Authenticode trust certificates, or change `LastDailySummaryDate`.

## Testing before scheduling

One-line commands (run from the repository root; use `-Tenant prod` for production):

```text
pwsh -NoProfile -ExecutionPolicy Bypass -File "SmartM365\SmartInventory\Orchestrator\SmartM365-Inventory-Orchestrator.ps1" -Tenant test -DryRun
```

```text
pwsh -NoProfile -ExecutionPolicy Bypass -File "SmartM365\SmartInventory\Orchestrator\SmartM365-Inventory-Orchestrator.ps1" -Tenant test -Once
```

Optional: force one safe job through a single tick:

```text
pwsh -NoProfile -ExecutionPolicy Bypass -File "SmartM365\SmartInventory\Orchestrator\SmartM365-Inventory-Orchestrator.ps1" -Tenant test -Once -Force M365-VerifiedDomains-Inventory
```

## Troubleshooting

- **Is the loop alive?** Check `Orchestrator-Heartbeat.json` (timestamp must move every tick) and the daily orchestrator log. The log also emits `Heartbeat: alive; ...` every `OrchestratorHeartbeatLogIntervalMinutes` minutes by default.
- **Exit code 3**: another instance holds the resident lock, or its ownership/storage cannot be inspected safely. Confirmed stale valid payloads can be recovered; malformed or inaccessible locks are preserved for investigation. Never delete a live guard file.
- **A job never starts**: check `Enabled`, the server allowlist (the startup log lists "Jobs not allowed on this server"; `-DryRun` shows the effective allowed list per job), the `-Only`/`-Skip` filters, the dependency chain (a parent pending retry blocks dependents), and the concurrency queue messages in the log.
- **Job marked `Interrupted`**: the child PID disappeared while the orchestrator was down (reboot, kill, crash). The retry policy applies; check the job log for partial output.
- **Job marked `Skipped`**: previous run still in progress at the new occurrence (overlap guard), or missed occurrence with `MissedRunPolicy=Skip`.
- **Job marked `BlockedDependencyFailed` or `BlockedDependencyTimeout`**: a required dependency failed with `ContinueOnError=false`, or dependencies kept blocking longer than the configured wait timeout.
- **No emails**: verify `SmtpServer`, `From`, `To`/`ErrorMailTo` (global or local values), `JobMailMode`, and DNS/IPv4 reachability of the relay; pin `RelayIp` when DNS is unreliable.
- **Manifest changes ignored**: the file is reloaded only when its timestamp changes and it validates; an invalid manifest is rejected (error email) and the last valid version stays in effect.
- **Child exit code could not be read**: logged as an error and treated as Failed; check the job log and process history before retrying.
