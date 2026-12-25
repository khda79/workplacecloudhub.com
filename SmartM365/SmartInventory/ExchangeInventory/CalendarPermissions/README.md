# Exchange Online Calendar Permissions

`SmartM365-EXO-Mailboxes-CalPerm_Inventory.ps1` inventories Exchange Online mailbox calendar permissions.

- Runtime: PowerShell 7.
- Authentication: Exchange Online app-only certificate authentication.
- Data permissions: `Exchange.ManageAsApp` plus read-only Exchange RBAC; no Microsoft Graph data scope is required.
- Default mode: primary calendar with four persistent parallel workers.
- Progress (2.8+): the parent logs `Calendar permissions progress: processed/total` every 1,000 mailboxes, or after 5 minutes when at least one mailbox completed, with errors, warnings, rows, rate, ETA and per-worker counts. A collection that stops advancing writes nothing, so the orchestrator stalled-job alert still applies.
- Missing calendars (2.14+, parallel mode): a lookup that finds nothing is retried (up to 3 attempts, 10 s then 30 s, at most 30 minutes of waiting per worker). `NoCalendarFolder` is reported only when Exchange returned the folder list without a calendar; any other failure goes to `Exchange_EXO_MailboxCalendarPermissions_Errors.csv` with its cause. Recovered lookups are counted in the log.
- Output: `Exchange_EXO_MailboxCalendarPermissions_AllDomains.csv`.
- Weekly history: `Exchange\EXO\CalendarPermissions\WeeklyHistory`.

Use `-TopMailboxes N` for a bounded smoke test. Use `-ParallelThrottle 1` to force sequential primary-calendar processing.
