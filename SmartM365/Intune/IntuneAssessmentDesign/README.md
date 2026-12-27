# Smart Intune Assessment & Design

Compares a Microsoft Intune configuration with Microsoft recommendations, proposes prioritized changes, and writes the low-level design (LLD) documents. **It never changes a tenant.**

It reads the tenant once with Microsoft Graph (GET requests only), writes a collection on your disk, then works offline.

## What it does

- Reads 41 kinds of Intune objects and 15 connectors and tenant states: see [COVERAGE-MATRIX.md](Docs/COVERAGE-MATRIX.md).
- Shows conflicts and duplicates between assigned objects.
- Can also read Conditional Access and the automatic enrollment scope of Microsoft Entra: see [The Entra option](#the-entra-option).
- Applies 70 rules. Each one names the Microsoft page it comes from: see [RULES-CATALOG.md](Docs/RULES-CATALOG.md).
- Gives each recommendation a priority from P1 to P4, and shows how it was calculated.
- Can also start from a backup of Smart Intune Backup & Recovery, without any sign-in: see [Start from a backup](#start-from-a-backup-optional).
- Records your decisions: accepted, rejected or deferred. Nothing is applied. You can change a priority, with a reason; the calculated one stays visible.
- Records accepted exceptions to a rule, with a reason and an end date.
- Gives a score for each area, always with the part that could not be evaluated and the number of points to check by hand. Above 30 %, there is no score.
- Writes the as-is LLD and the target LLD (Word), and the list of changes (Excel), in English or French, with three levels of detail and optional anonymization.

Data that was not read never gives "Compliant".

## Requirements

Windows and PowerShell 7.5 or later. Reading a tenant also needs the module `Microsoft.Graph.Authentication` 2.35.1 or later. Office and other tools are not needed.

## The window

Start `Start-SmartM365-IntuneAssessmentDesign-GUI.cmd`. To try it without a tenant, start `Start-SmartM365-IntuneAssessmentDesign-Demo.cmd`: it opens two fictitious tenants, Contoso (many gaps) and Fabrikam (almost compliant), and deletes its files when it closes.

| Page | Use |
| --- | --- |
| Source | Read a tenant, or open a collection, an assessment or a backup. Keep the decisions of an earlier assessment |
| Coverage | What was read, empty or refused, with the reason and the permission |
| Configuration | Objects, settings and assignments |
| Findings | Result of each rule with its evidence and source, score, exceptions |
| Recommendations | Accept, reject or defer one or several lines; change a priority |
| Documents | Write the Word and Excel files; see the aliases of the anonymized documents |

During an analysis, a small window shows the current step, the number of steps left and the item being read. `Hide` lets the analysis go on; `Stop` is offered while a tenant is read.

The window and the command line use the same functions and give the same result. Ctrl+F goes to the search field, F5 refreshes the list of files.

## Read a tenant

1. Create the configuration file: copy `SmartM365-IntuneAssessmentDesign.config.template.json` to `SmartM365-IntuneAssessmentDesign.config.json` and fill in a profile. Or copy profiles once from another configuration file: `-Action ImportProfiles -Path <file>`.
2. Run the collection.

```powershell
pwsh -File $app -Action Collect -Tenant test
pwsh -File $app -Action Collect -Tenant prod -CertificateThumbprint <certificate that encrypts the collection>
```

- `Environment` is `Test` or `Production`. Anything else is handled as `Production`: the collection is encrypted, with `-ArchivePassword` or `-CertificateThumbprint`, unless you accept the risks (see [Without encryption](#without-encryption)). The key of the certificate must be able to decrypt: a key made for signing only is refused before the tenant is read.
- `AuthMode` is `Certificate` (application) or `Delegated` (sign-in window).
- `-SignIn`, or the list `Sign-in` in the window, chooses another way for one run, without changing the profile: `Certificate`, `Interactive` (your account, with the application of the profile) or `InteractiveMicrosoft` (your account, with the application of the Microsoft Graph PowerShell module).
  - `Interactive` needs an application with the platform "Mobile and desktop applications", the address `http://localhost`, and delegated read permissions.
    Without the address, Microsoft shows AADSTS500113 in the browser and the tool keeps waiting: stop it and choose another sign-in.
  - `InteractiveMicrosoft` needs a window: the one of the tool, or a PowerShell window that you see, not a background task.
  - `InteractiveMicrosoft` can show a Microsoft consent page: read it before you accept. The tool requests `*.Read.All` only.
- Only `*.Read.All` permissions are requested: `DeviceManagementConfiguration`, `DeviceManagementApps`, `DeviceManagementServiceConfig`, `DeviceManagementScripts`, `DeviceManagementRBAC`, `DeviceManagementManagedDevices`, `Group` and `Organization`. Without one of them, the related types are reported as refused.
- **Read only is guaranteed by the code of this tool, not by the rights of the account.** When the signed-in identity can change the tenant, a warning is shown and logged.
- Each run writes the list of its requests in the `Logs` folder: method, address and status, never a value.

### The Entra option

Off by default. With it, the tool also reads the Conditional Access policies, the named locations and the MDM and MAM user scopes. Without it, no address of this kind is accepted, and the related rules give "Not evaluated" or "Check by hand".

```powershell
pwsh -File $app -Action Collect -Tenant test -IncludeEntra
```

- It needs one more permission, `Policy.Read.All`, for the application or the signed-in user. An administrator must grant it. Without it, these types are "Access denied" and the rest is read.
- Microsoft Graph gives the MDM and MAM user scopes with a delegated sign-in only. With a certificate, nothing is sent and the scope must be checked by hand.
- User accounts named in a policy are counted, never stored. Roles and applications are shown by their id.
- A policy in report-only mode does not count as a protection. When a policy covers only a part of the users, resources or platforms, the result is "Check by hand": several policies can cover everything together.

### Start from a backup (optional)

A backup of Smart Intune Backup & Recovery (folder or `.ibrenc`, backup format 1 to 3) can be converted into a collection, offline. In the window, open it like a collection. The other tool is not needed, and this tool works without the file `Modules/SmartM365.IntuneAssessmentDesign.IbrSource.psm1`.

```powershell
pwsh -File $app -Action Import -BackupPath <backup>
```

- The backup is only read. Its file of secrets is never opened, and script contents are removed from the collection.
- A backup does not hold the connectors, the licenses, the Entra option or the number of devices: these types are "Not in the source" and their rules "Not evaluated". A backup of version 0.3.0 or 0.4.0 holds 32 types instead of 41.
- A backup does not hold the names of the settings either: the documents build them from the technical names, marked `*`.
- The collection is encrypted, unless a `Test` profile of this tool names the same tenant or you accept the risks of files [without encryption](#without-encryption).

## Try it with fictitious data

```powershell
$app = '.\SmartM365-IntuneAssessmentDesign.ps1'
pwsh -File .\Tools\SmartM365-IntuneAssessmentDesign-NewDemoCollection.ps1 -Path C:\Temp\Contoso
pwsh -File $app -Action Assess -CollectionPath C:\Temp\Contoso
pwsh -File $app -Action Decide -AssessmentPath <assessment> -RecommendationId <id> -Decision Accepted -Owner 'Workplace team' -DueDate 2027-02-15
pwsh -File $app -Action Export -AssessmentPath <assessment> -Document AsIs,Target,Changes -Language en
```

`Assess` shows the path of the assessment and the id of each recommendation. The target LLD needs a decision for each P1 and P2 recommendation; `-Draft` writes a draft without them.

`-Detail` changes the Word files: `Summary` (one line for each object), `Standard` (the settings) or `Full` (also ids and technical names). When the appendices are longer than 1000 lines, they go to a second Word file.

### Anonymized documents

```powershell
pwsh -File $app -Action Export -AssessmentPath <assessment> -Document AsIs,Target,Changes -Anonymize -AnonymizeTerm 'Brand,Site'
pwsh -File $app -Action ListAliases -AssessmentPath <assessment>
```

The names of the tenant, groups, objects and persons, the addresses, the ids and the texts typed by an administrator are replaced by aliases such as `Group-001`. A value stays only when it is clearly an option of Microsoft, a number, a version or a date; descriptions are removed. An alias is the same in every export of an assessment. The list of aliases is saved with the assessment, never in a document: do not share it.

**A person must read the documents before they are shared.** A name typed in a reason, or a brand that is also a common word, can stay: add these words with `-AnonymizeTerm`. Identical names share one alias.

### Questions that Intune cannot answer

Intune does not show the antivirus of another vendor, or the settings of Group Policy and Configuration Manager. The tool asks: antivirus, firewall, disk encryption, local administrator password and updates on Windows, antivirus on macOS. The window asks after an analysis, and later with `Questions...` on the page Findings.

```powershell
pwsh -File $app -Action ListQuestions -AssessmentPath <assessment>
pwsh -File $app -Action Answer -AssessmentPath <assessment> -QuestionId windows.antivirus -Answer OtherProduct -Product 'Contoso Antivirus'
```

- No answer, or "I do not know": what was not found in Intune is "Check by hand". A wrong or partial value read in Intune stays a finding.
- An open question can hide a P1 or P2 recommendation: the final target LLD is refused and `-FailOnPriority` fails until you answer. `-Draft`, or an exception on the rule, remains possible.
- Another tool: "Check by hand". Another product: "Not applicable", or "Check by hand" when Microsoft still recommends something, such as Windows Firewall.
- An answer never makes a rule compliant. It can be changed, is kept by the next assessment, and is written in the documents with its author and date.

To accept a deviation until a date, for a whole rule or for one recommendation:

```powershell
pwsh -File $app -Action AddException -AssessmentPath <assessment> -RuleId IAD-SEC-010 -Reason 'Another product is used' -ExpiresOn 2027-06-30
pwsh -File $app -Action RemoveException -AssessmentPath <assessment> -RuleId IAD-SEC-010
```

The finding stays visible. After its end date, the exception no longer counts.

To change a priority: `-Action SetPriority -AssessmentPath <assessment> -RecommendationId <id> -Priority P3 -Reason '...'`. `Calculated` gives the first value back.

Other actions: `Verify` (checks a collection), `ListAliases`, `ListTypes`, `ListRules`, `ValidateRules`. With `-PreviousAssessmentPath`, `Assess` keeps the earlier decisions, also those without recommendation this time, for example after a refused type; `-PreviousArchivePassword` gives the password of the earlier assessment when it is another one; a decision whose evidence has changed becomes "To review".

| Exit code | Meaning |
| --- | --- |
| 0 | Success |
| 1 | Error, or open recommendation with `-FailOnPriority` |
| 2 | Incomplete collection: the result is written, with the problems listed |
| 3 | Sign-in |
| 4 | Collection, assessment or archive that cannot be used |
| 5 | Refused for safety |

## Data and privacy

- Results go to `SmartM365\IntuneAssessmentDesign` in your Documents folder, or to `-OutputPath` (also accepted by the window and its `.cmd` file). A folder inside a Git repository is refused; a synchronized or network folder gives a warning.
- **When OneDrive synchronizes your Documents folder, the results are also copied to the cloud.** Use `-OutputPath` with a local folder to avoid it.
- Script contents and secret values are removed before a collection is written. Only the size, the hash and the line numbers of possible secrets are kept.
- In a command line of an application, a password, a key or a token is masked. A line that builds a credential is masked whole. The search knows usual forms only and is never complete: read the documents before you share them.
- Collections and assessments can be encrypted (`.iadenc`, AES-256-GCM) with a password or a certificate. This is the default for production. They are opened in memory only, up to 512 MB.
- **Word and Excel files are not encrypted.** Check where you keep them and who receives them.
- Nothing is deleted for you. The log names the collections older than 90 days (the last 3 left out), the assessments older than one year and the documents older than 30 days: delete them when they are no longer needed.
- The search for secrets finds usual forms only. A script without a sign can still hold one.

### Without encryption

You can write readable files, also for production. The tool shows the risks and continues only after you accept them. Encryption stays the first choice.

- In the window: choose `None` in the list `Encryption`, read the risks, check the box, then `Continue without encryption`.
- On the command line: add `-NoEncryption` to `Collect`, `Import` or `Assess`, then type `ACCEPT`. In a script, add `-AcceptUnencryptedRisk` as well.
- The name and the date are written in the log, in the collection and in the assessment.

## Limits of this version

- Microsoft Graph beta can change without notice.
- LAPS in Microsoft Entra and the members of the Entra roles are not read: these points must be checked by hand. So are Conditional Access and automatic enrollment without the Entra option.
- The members of the groups are not read: a setting assigned to groups only is "Partial", even when these groups hold every device.
- Setting names marked `*` in the documents are built from the technical name.
- Microsoft Graph gives no name for the connectors of Defender and mobile protection: the documents show their id.
- The documents do not show the groups assigned to a scope tag: they are not collected.
- Anonymizing a tenant of 5,000 objects takes about one minute.

## License

GPL-3.0-only, like this repository. Provided as is, without warranty.
