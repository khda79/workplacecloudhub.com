# Smart Intune Assessment & Design

Compares a Microsoft Intune configuration with Microsoft recommendations, proposes prioritized changes, and writes the low-level design (LLD) documents. **It never changes a tenant.**

It reads the tenant once with Microsoft Graph (GET requests only), writes a collection on your disk, then works offline.

## What it does

- Reads 41 kinds of Intune objects and 15 connectors and tenant states: see [COVERAGE-MATRIX.md](COVERAGE-MATRIX.md).
- Shows conflicts and duplicates between assigned objects.
- Applies 6 rules. Each one names the Microsoft page it comes from: see [RULES-CATALOG.md](RULES-CATALOG.md).
- Gives each recommendation a priority from P1 to P4, and shows how it was calculated.
- Records your decisions: accepted, rejected or deferred. Nothing is applied.
- Writes the as-is LLD and the target LLD (Word), and the list of changes (Excel), in English or French.

Data that was not read never gives "Compliant".

## Requirements

Windows and PowerShell 7.5 or later. Reading a tenant also needs the module `Microsoft.Graph.Authentication` 2.35.1 or later. Office and other tools are not needed.

## Read a tenant

1. Create the configuration file: copy `SmartM365-IntuneAssessmentDesign.config.template.json` to `SmartM365-IntuneAssessmentDesign.config.json` and fill in a profile. Or copy profiles once from another configuration file: `-Action ImportProfiles -Path <file>`.
2. Run the collection.

```powershell
pwsh -File $app -Action Collect -Tenant test
pwsh -File $app -Action Collect -Tenant prod -CertificateThumbprint <certificate that encrypts the collection>
```

- `Environment` is `Test` or `Production`. Anything else is handled as `Production`: the collection must be encrypted, with `-ArchivePassword` or `-CertificateThumbprint`.
- `AuthMode` is `Certificate` (application) or `Delegated` (sign-in window).
- Only `*.Read.All` permissions are requested: `DeviceManagementConfiguration`, `DeviceManagementApps`, `DeviceManagementServiceConfig`, `DeviceManagementScripts`, `DeviceManagementRBAC`, `DeviceManagementManagedDevices`, `Group` and `Organization`. Without one of them, the related types are reported as refused.
- **Read only is guaranteed by the code of this tool, not by the rights of the account.** When the signed-in identity can change the tenant, a warning is shown and logged.
- Each run writes the list of its requests in the `Logs` folder: method, address and status, never a value.

## Try it with fictitious data

```powershell
$app = '.\SmartM365-IntuneAssessmentDesign.ps1'
pwsh -File .\Tools\SmartM365-IntuneAssessmentDesign-NewDemoCollection.ps1 -Path C:\Temp\Contoso
pwsh -File $app -Action Assess -CollectionPath C:\Temp\Contoso
pwsh -File $app -Action Decide -AssessmentPath <assessment> -RecommendationId <id> -Decision Accepted -Owner 'Workplace team' -DueDate 2027-02-15
pwsh -File $app -Action Export -AssessmentPath <assessment> -Document AsIs,Target,Changes -Language en
```

`Assess` shows the path of the assessment and the id of each recommendation. The target LLD needs a decision for each P1 and P2 recommendation; `-Draft` writes a draft without them.

Other actions: `Verify` (checks a collection), `ListTypes`, `ListRules`, `ValidateRules`. With `-PreviousAssessmentPath`, `Assess` keeps the earlier decisions; a decision whose evidence has changed becomes "To review".

| Exit code | Meaning |
| --- | --- |
| 0 | Success |
| 1 | Error, or open recommendation with `-FailOnPriority` |
| 2 | Incomplete collection: the result is written, with the problems listed |
| 3 | Sign-in |
| 4 | Collection, assessment or archive that cannot be used |
| 5 | Refused for safety |

## Data and privacy

- Results go to `%LOCALAPPDATA%\SmartM365\IntuneAssessmentDesign`, or to `-OutputPath`. A folder inside a Git repository is refused; a synchronized or network folder gives a warning.
- Script contents and secret values are removed before a collection is written. Only the size, the hash and the line numbers of possible secrets are kept.
- Collections and assessments can be encrypted (`.iadenc`, AES-256-GCM) with a password or a certificate. This is mandatory for production. They are opened in memory only, up to 512 MB.
- **Word and Excel files are not encrypted.** Check where you keep them and who receives them.
- The search for secrets finds usual forms only. A script without a sign can still hold one.

## Limits of this version

- Six rules only. Microsoft Graph beta can change without notice.
- Setting names marked `*` in the documents are built from the technical name.
- No exceptions, score, anonymization or window yet.

## License

GPL-3.0-only, like this repository. Provided as is, without warranty.
