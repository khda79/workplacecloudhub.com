# Smart Intune Assessment & Design

Compares a Microsoft Intune configuration with Microsoft recommendations, proposes prioritized changes, and writes the low-level design (LLD) documents. **It never changes a tenant.**

Version 0.1.0 is a first offline step: it works from a collection already on the disk and has **no network code**. It cannot read a tenant yet.

## What it does

- Reads 5 Intune types: scope tags, assignment filters, compliance policies, endpoint security policies, Windows PowerShell scripts.
- Applies 6 rules. Each one names the Microsoft page it comes from: see [RULES-CATALOG.md](RULES-CATALOG.md).
- Gives each recommendation a priority from P1 to P4, and shows how it was calculated.
- Records your decisions: accepted, rejected or deferred. Nothing is applied.
- Writes the as-is LLD and the target LLD (Word), and the list of changes (Excel), in English or French.

Data that was not read never gives "Compliant". In this version, a setting that is not found is often "Not evaluated", because it can be in a type that is not read yet.

## Requirements

Windows and PowerShell 7.5 or later. No module, no Office and no other tool is needed.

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
| 4 | Collection, assessment or archive that cannot be used |
| 5 | Refused for safety |

## Data and privacy

- Results go to `%LOCALAPPDATA%\SmartM365\IntuneAssessmentDesign`, or to `-OutputPath`. A folder inside a Git repository is refused; a synchronized or network folder gives a warning.
- Script contents and secret values are removed before a collection is written. Only the size, the hash and the line numbers of possible secrets are kept.
- Collections and assessments can be encrypted (`.iadenc`, AES-256-GCM) with a password or a certificate. This is mandatory for production. They are opened in memory only, up to 512 MB.
- **Word and Excel files are not encrypted.** Check where you keep them and who receives them.
- The search for secrets finds usual forms only. A script without a sign can still hold one.

## Limits of this version

- The technical names of the endpoint security settings come from the Microsoft documentation and are not confirmed in a tenant. The four rules that use them give "Not evaluated" on data that is not fictitious.
- Setting names marked `*` in the documents are built from the technical name.
- No exceptions, score, anonymization or window yet.

## License

GPL-3.0-only, like this repository. Provided as is, without warranty.
