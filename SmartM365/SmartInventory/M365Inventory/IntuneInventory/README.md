# Intune Inventory

Intune-focused inventory and export scripts, grouped under `SmartInventory/M365Inventory` because they feed the same reporting and dataset layer as the Microsoft 365 inventory exports.

## Organization

- `Applications/`: discovered app inventory from Intune.
- `Autopilot/`: Windows Autopilot device inventory.
- `Devices/`: managed device, BIOS, compliance, system, and upgrade eligibility inventories.
- `EndpointAnalytics/`: read-only standard Endpoint Analytics exports for scores, startup performance, application reliability, and work-from-anywhere reporting. Advanced Analytics is excluded.
- `RBAC/`: Intune RBAC group membership inventories.
- `WindowsUpdate/`: Windows Update and Autopatch reporting from Intune.
- `WindowsUpdate/Archive/`: superseded Intune Windows Update inventory versions kept for reference.

`Export-IntuneRemediations.ps1` remains at the folder root because it is a utility for exporting remediation packages rather than a device inventory report.

## Recurring Device System observations

Run `SmartInventory.cmd Intune-DeviceSystemRemediation-Create`
to create the package with interactive Graph sign-in (the tenant comes from `-Tenant`, then `SMARTM365_ORCHESTRATOR_TENANT`, then `DefaultTenant` of `SmartM365.global.local.json`).
The standalone script also accepts `-Tenant test` and requires the delegated
`DeviceManagementScripts.ReadWrite.All` permission. It refuses to update a
package with the same name, prints the new package GUID, verifies zero
assignments, and saves the GUID as `DeviceHealthScriptId` in the Device System
collector's private `.local.json.txt` file under the same SmartM365 root.
Creation does not define a schedule or target any device or user. The launcher
does not run the inventory collector. When run from an isolated worktree, pass
`-ConfigRoot` pointing to the operational SmartM365 root that contains both the
private tenant profile and the collector configuration.

For an already-created package, run the same launcher on the operational host
with `-ExistingDeviceHealthScriptId <GUID>`. It verifies the package in Intune
and saves its ID without creating a second package or changing assignments.
An existing different collector ID is never overwritten. Git mirrors do not
carry the ignored `.local.json.txt` file, so run this on the collector's host.

`Devices/SmartM365-Detect-DeviceSystemInfo.ps1` is the detection script for a
detection-only Intune Remediations package. Assign it to the intended Windows
device group, run it as SYSTEM in 64-bit PowerShell, and schedule it daily. It
reports Secure Boot, BIOS, firmware, last boot, Windows Security Center AV
registration, Windows Update reboot requirement, OS-volume BitLocker, and the
last local console sign-in found in the Security log. The sign-in check accepts
event 4624 types 2 and 11; it excludes network, service, unlock, and Remote
Desktop logons. The scan reads at most the latest 512 matching Security events;
no user found in that scan or an inaccessible log is reported as unavailable.
The account name is personal data in the Intune script output and exported CSV;
restrict access and retention accordingly. Microsoft advises against collecting
personal data through Remediations, so assess this deployment before assignment.
If Intune signature enforcement is enabled, the signing certificate must be
trusted on the devices.

After Intune has reported pilot results, the collector reads the saved package
ID from its private configuration and reads only that package's `deviceRunStates`;
it does not fall back to the older Platform Script for missing devices. `LocalObservationUtc`,
`LocalDataSource`, and `LocalDataFreshness` make the source and age explicit.
`PlatformScriptLastUpdate` remains a compatibility alias for prepared evidence.
The collector continues to read the legacy Platform Script until the new ID is
configured. Do not disable the old assignment before pilot output, coverage,
and downstream CSV checks are complete.

Intune reports changed recurring output promptly and unchanged output at least
every seven days. `LocalDataFreshness` considers a recurring report stale after
192 hours. A daily device execution is therefore not evidence of a daily
cloud report. The production run, package assignment, and CSV publication are
operator actions; offline tests do not qualify them.

## Graph paging and partial-result safeguards

The consolidated Graph candidate updates only transport and publication safety in
Discovered Apps 1.25, Device System 2.5, BIOS 1.12, Compliance 1.16, Upgrade
Eligibility 1.20, RBAC 1.13, Remediations export 1.9, Windows Update status 1.33
and Autopatch alerts 1.16. Manual collection pages must expose `value`, repeated
`@odata.nextLink` values are rejected, and exhausted later-page failures return no
partial collection.

Device System 2.5 deliberately uses managed-device pages of 500 with a 500 ms
inter-page pause and permits eight transient retries, each bounded by Graph's
`Retry-After` value and the existing retry cap. This favors a longer collection
over an incomplete publication. It does not change Graph permissions, CSV schemas,
export names, or inventory interpretation; the existing `DeviceManagement*` read
permissions remain sufficient.

Compliance device summary and policy detail are separate completeness domains. A
complete device list can still refresh `Intune_Devices_Compliance.csv`; if any
policy or setting-state lookup is incomplete, the detailed policy CSV is not
promoted and its preceding `DATA-LAST` version remains in place. Discovered Apps
retains its resume/cache and physical-row gates and now promotes the validated
relation CSV atomically.

Permissions, configuration files, CSV schemas, filenames and business algorithms
are unchanged. Detailed synthetic audit evidence is retained outside the public
repository and does not establish tenant qualification.

Windows 11 Readiness Issues 1.21 used the shared atomic publisher for detail,
summary, archives and weekly manifest. Its readiness classification and input
contract were unchanged.

## Current application and readiness retention

Discovered Apps 1.34 keeps five weekly detail snapshots. Before a week leaves
that window, its summary is copied to `SummaryHistory/<ISO week>/` with a SHA-256
and original source timestamp manifest. The summary and manifest must be
published to SharePoint before the shared history helper deletes the older
weekly folder. `New-ApplicationInventoryEvidence.ps1` 1.2.0 reads these compact
summaries together with the five detailed weeks, so trend weeks remain present.
Deploy that evidence reader and set the server's per-script
`WeeklyHistoryRetentionWeeks` to `5` before the next collector run. Verify the
compact summaries and a prepared-evidence build before clearing old SharePoint
weekly folders; local retention alone does not delete remote copies.

Windows 11 Readiness Issues 1.31 no longer creates daily `Archive` copies. After
a successful run it removes legacy timestamped copies only when the matching
SharePoint deletion is verified. Current detail, summary and weekly history stay
published. Old synchronized copies that are absent from the server still need
separate SharePoint cleanup.

## Windows Update country breakdown

The Windows Update status summary email places one combined country table between
Windows version distribution and Fleet OS coverage. Its Intune portion covers enabled Windows
rows in `Intune_Devices_Inventory.csv`, once per managed Device ID. A device is
included only when its exact Azure AD Device ID matches an Entra DeviceId with
`AccountEnabled=True` or an AD ObjectGUID with `Enabled=True`. It shows
Windows 11, Windows 10, unknown/other OS, and totals for each primary user's
Entra `CountryOrRegion`. Country is joined through the managed device's UserId
and the active-user Object Id. It is not the device's physical location.
Missing or ambiguous user IDs, users absent from the active-user snapshot,
and blank countries are counted under `Country unknown`. There is no UPN or
device-name inference. OS family uses the Intune OS version build (Windows 11
at build 22000 or later; Windows 10 from build 10240 through 21999).

The same table splits each Intune Windows device into exclusive Feature Update
policy groups: the selected reference policy, another exported Feature Update
policy only, or neither exported policy. Reference-policy membership takes
precedence when a device occurs in both. These groups describe policy report
presence, not confirmed Windows Autopatch enrollment. The reference-policy
report can contain Device IDs absent from the current Intune inventory; those
are disclosed separately rather than added to the Intune total. Disabled
devices and those without positive enabled evidence are excluded and counted
separately. The top Windows version distribution uses the same enabled
Intune-plus-unmatched-AD scope as the country table, with percentages calculated
from its combined total. If that scope cannot be reconciled, the distribution
shows an unavailable notice rather than reference-policy counts. Fleet OS
coverage and severity retain their reference-policy scope and are not
activation filtered. That coverage uses the current Graph report `OSVersion`
(with the Entra fallback); the top distribution and country table use Intune
`OS version` and AD `OperatingSystemShortName`. Their Windows 10/11 counts
therefore need not match Fleet OS coverage.

The same country rows also include enabled AD Windows 10/11 computer objects with no exact
match from AD ObjectGUID to Intune Azure AD Device ID. The enabled rule is the
same Entra-or-AD rule, using the AD ObjectGUID as the identity. It also shows
the subset active in the last 45 days in a note below the table. The selected
tenant profile's private `AdComputerNameCountryPrefixes` JSON object maps the
first two letters of the AD computer `Name` to a country label. This mapping
is kept in the ignored `Config/Tenants/<profile>.local.json.txt`; it is not
published in the repository. Unmapped or short names use `Country unknown`.
The Intune and AD country sources have different meanings: primary user's
Entra country versus computer-name prefix, neither a verified physical location.
Each row shows the combined OS totals plus separate Intune and unmatched AD
counts. The table header uses `OS VERSION UNKNOWN` for unclassified builds,
matching the top distribution. The Intune policy columns exclude the AD count.
No exact match does not prove that a
computer is unenrolled: identity differences, synchronization and snapshot
timing can prevent a join. Such differences can also make one physical PC
appear twice in the combined count. The AD Windows 10/11 family
comes from AD `OperatingSystemShortName`.

The table reads `Intune_Devices_Inventory.csv`, `M365_Entra_Devices.csv`,
`AD_Computers_AllDomains.csv`, and `M365_Users_Active.csv` from the tenant's
DATA-LAST snapshot. Their last write times must be no older than
`CountrySourceMaxAgeHours` (48 hours by
default). CSV rows use the effective `TenantKey` from the selected tenant
profile, which can differ from the `-Tenant` profile name. Missing, stale,
invalid, or non-reconciling sources display an unavailable notice for the
combined table rather than an inferred partial total. The CSV export and fleet
severity remain unchanged. The `OnChange` mail state includes the Intune, AD,
and combined per-country breakdowns when available.

The Feature Update rows used by the email are the current Graph report rows in
memory. They are already scoped to the selected tenant and receive their
`TenantKey` column only when the CSV is published. The breakdown accepts these
untagged in-memory rows; if policy rows already have a `TenantKey`, they must
match the effective key.

Each policy export job is awaited for up to `ExportJobTimeoutSeconds`
(3600 seconds by default, accepted range 300-7200). A job still in progress at
that limit fails the run without creating a new job, because a new job restarts
the Intune processing. A new job is created once only when the status stays
unreachable, the job fails, or its download URL cannot be used.

## Endpoint Analytics

`EndpointAnalytics/SmartM365-EndpointAnalytics-Inventory.ps1` exports standard Endpoint Analytics reports through Microsoft Graph `deviceManagement/reports/exportJobs`. Microsoft currently requires `DeviceManagementManagedDevices.ReadWrite.All` to create the temporary export-job resource, although the collector performs no device, policy, baseline, assignment, or remediation change.

Battery Health device details (`BRDeviceBatteryAgg`) are optional via `-IncludeBatteryHealth`; other Battery Health reports, Resource Performance (`EAResourcePerf*`), Anomalies (`EAAnomaly*`), Device Timeline, and Device Query remain excluded.

See `EndpointAnalytics/README.md` for report names, mappings, CSV grains, API-version rationale, and validation examples.
