# Smart Intune Backup & Recovery 0.4.0 (preview)

Release date: to be set at publication.

This version changes the windows only. The engine, the command line, the backup format, the catalog and the support levels are those of 0.3.0; only the version number written in the logs, backups and reports changes.

## Preview status

Use this preview on test tenants.

| | |
| --- | --- |
| Validated levels | unchanged: 13 types `Full`, 14 types `Partial`, 5 types `None` ([COVERAGE-MATRIX.md](COVERAGE-MATRIX.md)) |
| Live validation | done with 0.3.0 on a test tenant, with fictitious objects. The windows of 0.4.0 were not used on a real tenant |
| Tests of 0.4.0 | offline: Pester suite, scripted scenario of the three windows, and by hand on screen in demonstration mode: mouse in the three windows, keyboard and resizing of the panes in the viewer |
| Limits of the restore | those of 0.3.0, all still valid: read the [limits of 0.3.0](RELEASE-NOTES-0.3.0.md#limits) before a restore |

Backups made with 0.3.0 open in 0.4.0, and the other way round: the backup schema is still 3.

## Home window

- `Start-SmartM365-IntuneBackupRecovery.cmd` opens a home window with two choices: **Backup and restore** and **Backup viewer**. The opening screen shows for 6 seconds, on this window only.
- Each tool runs in its own process: closing the home window never stops a backup or a restore. A second click brings the open tool to the front.
- **Demonstration mode** opens either tool on fictional data. The documentation and the release notes open from the same window.
- The launchers of 0.3.0 still open the backup and restore window directly.

## Backup viewer

A new window to read a saved backup offline, in an order close to the Intune admin center.

- **Read only**: no sign-in, no Graph request, no restore button, no change in a backup. The only file it writes is its log.
- Opens a backup folder or an encrypted archive (`.ibrenc`, password or certificate) with the integrity check of the engine.
- Menu by area, list of objects with search, type and state filters, and one sheet per object: overview, properties, assignments, scope tags, references, JSON. A reference to another object of the backup can be opened.
- **Backup health** lists the damaged, missing or added files, the types that failed, the missing secrets and the known limitations.
- **Secrets**: recognized secret values are removed before the backup is shown, and are never displayed. Scripts and custom OMA-URI values are hidden until **Show content** is ticked, with a warning, because an administrator may have typed a secret in them that the tool cannot recognize.
- An encrypted archive is extracted to a temporary folder only while it is opened. If an opening was interrupted, the viewer reports the folder left behind and offers to remove it after 24 hours, with a confirmation.

## Backup and restore window

- New look, shared by the three windows, and layouts that fit small windows and the 125 % and 150 % scales.
- The JSON of the **Backups** tab hides secrets, scripts and custom values like the viewer.
- Messages and the archive password use windows of the same style.
- One click ticks a type or a rollback operation; 0.3.0 needed two.
- Tab goes through the controls in reading order and stops once per table; the arrow keys move inside a table.
- Every protection of 0.3.0 is unchanged: `BackupOnly` profiles, dry run, typed target tenant id, Production confirmation, resume and rollback checks.

## Limits of the windows

- Opening a large backup takes time, because every file is checked: for 5,000 fictional objects, about 30 seconds for a folder and 70 seconds for an encrypted archive on the development computer. The window stays usable and shows the elapsed time.
- One unreadable object file whose hash is right (for example without its type) prevents the whole backup from opening.
- The viewer recognizes secrets by the paths of the catalog and by property names. A secret typed in a name, a description or another free text field cannot be recognized and is shown.
- The 125 % and 150 % scales were checked on rendered windows, not by changing the scale of Windows.

## Requirements

Windows, PowerShell 7.5 or later (7.6 LTS recommended). `Microsoft.Graph.Authentication` 2.35.1 or later is needed to connect to a tenant, not for the viewer. Try the demonstration first: open `Start-SmartM365-IntuneBackupRecovery.cmd` and tick **Demonstration mode**.

---

Product page: [Smart Intune Backup & Recovery](https://workplacecloudhub.com/tools/smart-intune-backup-recovery/) | More tools: [workplacecloudhub.com/tools](https://workplacecloudhub.com/tools/)
