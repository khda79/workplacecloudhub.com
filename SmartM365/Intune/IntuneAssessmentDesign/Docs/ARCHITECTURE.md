# Architecture

```text
Microsoft Graph (GET) > Collection > Facts > Rules > Findings > Recommendations > Decisions > Documents
```

The files to start, the configuration and the README are in the main folder. The rest is in folders:

| Folder | Content |
| --- | --- |
| `Modules` | The engine, one file for each module below |
| `Gui` | The parts of the window, its icon and its logo |
| `Catalog`, `Rules`, `Labels` | Data: types read, products with an Intune service plan, rules and fact map, texts and descriptions in English and French |
| `Demo` | The two fictitious tenants |
| `Docs` | This page, coverage, list of rules, release notes |
| `Tests`, `Tools` | Development only |

| Module | Role |
| --- | --- |
| `Core` | Log, JSON, object paths, hashes, content of a collection, check of the output folder |
| `Catalog` | Catalog, rules, fact map and labels; checks the rules |
| `Privacy` | Signs of secrets, masking, removal of script contents |
| `Protection` | `.iadenc` archives, encrypted and opened in memory |
| `Config` | Tenant profiles, one-time copy from another file |
| `Graph` | The only network code: sign-in and one GET function |
| `Tenant` | Reads the types of the catalog in the tenant |
| `Collect` | Writes, reads and checks a collection |
| `IbrSource` | Optional: converts a backup of Smart Intune Backup & Recovery into a collection. No other module needs it |
| `Facts` | Settings of every format, platforms, assignments, conflicts, documentation model |
| `Rules` | Rule engine |
| `Recommend` | Grouping of the gaps, priority, order |
| `Decisions` | Decisions and their history |
| `Assessment` | Runs the rules; saves and opens an assessment |
| `Document` | Content of the documents, without any file format |
| `Anonymize` | Copy of an assessment with aliases in place of the names; search for names that stay |
| `Workflow` | The steps that the window and the command line share: read a tenant, assess, write the documents |
| `Gui.Data`, `Gui.Window`, `Gui.Theme`, `Gui.SignIn`, `Gui.Smoke` | The window: lines shown, layout, style, place of the sign-in window, automatic test |
| `Ooxml`, `Docx`, `Xlsx` | Word and Excel files, written with .NET only |

## Rules of the engine

A rule is data, never code. Operators on a setting: `equals`, `in`. On an object: `exists`, `absent`, `every` (each object has the right value, or a date far enough away). Others: `existsForEach` (one policy for each platform), `none` (sign of a secret), `noConflict`, `ask` (always checked by a person). `all` and `any` combine them. `appliesWhen` limits a rule to a platform, a type of object or a product in use.

Results for a setting, in this order:

1. The type was not read: **Not evaluated**.
2. The platform is absent, or there is no object: **Not applicable**.
3. A wrong value is assigned: **Noncompliant**, or **Partial** when a right value also exists.
4. The right value is assigned, but not to everyone: **Partial**.
5. An unknown value, or a damaged object of the same type: **Not evaluated**.
6. The right value is assigned to everyone: **Compliant**, or **Not evaluated** when a type that can hold another value was not read. That type is listed in `coverage`.
7. Nothing was found: **Not evaluated** while the setting can be in a type that was not read, otherwise **Noncompliant**.

With several conditions, a gap that was read is always kept. Without a gap, one condition that could not be evaluated prevents **Compliant**.

"Everyone" means all devices or all users, without filter or exclusion. Group members are not read.

## Questions

`Rules.json` also holds the questions: what Intune cannot say, with the rules and the effect of each answer (`Keep`, `Manual`, `NotApplicable`, `Open`). `Questions.psm1` applies the answers after the rules, on a copy. The result of Intune alone stays in `finding.base` and the recommendations set aside in `withheld`, so an answer can be changed without reading the tenant again. No effect gives **Compliant**.

## Files without encryption

A tenant that is not `Test` or `Demo` needs a key, or an acceptance (`acceptedBy`, `acceptedAt`) made after the risks were shown. It is written with the tenant in the manifest and in the assessment, and removed when the next assessment is encrypted. The functions that write refuse anything else.

## Priority

Risk (severity, 4 to 1), exposure (3 everyone or protection absent, 2 several groups or a filter, 1 one group or an exclusion, 0 none), urgency (3 when a date is passed or within 30 days, 1 within 60 days, otherwise 0). Dates are compared with the date of the collection.

P1: risk 4 and exposure 2 or more, or urgency 3. P2: risk 3 and exposure 2 or more, or risk 4. P3: risk 2, or risk 3 and exposure 1 or less. P4: risk 1.

When the devices were counted and none uses the platforms of a rule, the exposure is 0 and its date is not urgent.

A person can choose another priority with a reason. The choice is ignored when the evidence changes. The order follows the priority, the quick wins and the effort; a recommendation comes after those it depends on.

## Score

Points: Critical 8, High 4, Medium 2, Low 1; Partial counts half. Rules that do not apply and accepted exceptions are left out. The rules of the authors (`Field`) have their own score.

## Facts

`FactMap.json` lists the places where one logical setting can be: a Settings Catalog id, a property of a template, a legacy security policy. Values are translated to one vocabulary. An OMA-URI or an administrative template that names the setting without a known mapping gives an unknown value, so the rule answers **Not evaluated**.

## Conflicts and duplicates

The same setting in several assigned objects. Certain when they share a target, possible otherwise. Lists and repeated groups, such as firewall rules, are left out: Intune adds them.

## Texts and licenses of the documents

`Descriptions.json` holds what a chapter, a type or a unique object is, with the Microsoft Learn page of each text. The purpose of an object of the organization comes from its own description in Intune, or is left to a person in one table.

`Licenses.json` names the Intune service plans and the products that contain them, from the reference published by Microsoft. A subscription is kept by its service plans: the ones of the collection, otherwise the ones of this reference. A subscription that neither describes is named, never hidden.

## Look of the documents

The Smart365 theme (colors and fonts) and the copyright line are defined once, in the `Ooxml` module. Word and Excel files carry it as their own theme, and their styles refer to it: Word can change the colors or the fonts of a document in one action.

## Collection format

`manifest.json` (state of every type, SHA-256 of every file), `groups.json`, `labels.json` (published names of the settings used), `items/<type>/<object>.json`. The hashes find damage; they do not prove who wrote the collection. An encrypted archive is authenticated.

## Anonymization

The documents are built from an anonymous copy, so no writer of documents handles real names. The rule is to refuse by default: a value is kept only when it is known to be public (yes or no, number, version, date, published option of a setting, name of a Graph option in a property that holds no text). The aliases are saved in the decisions of the assessment, encrypted with it. After the documents are built and before they are written, their text is searched for every real name; the ones found are shown on the screen and only counted in the log.

## Read only

One function sends requests, and it has no method or body parameter. It holds the only `Invoke-MgGraphRequest` of the tool, with `GET` written in the code. An address outside the closed list of the catalog, or on another server, is refused before anything is sent. `Safety.Tests.ps1` reads the source code and fails on any other network or write command; it also checks that it finds one added on purpose. The sign-in itself sends POST requests to Microsoft Entra to get the token.

The window works in a second runspace. It may load WPF, make itself the owner of the sign-in window, and open a page of `learn.microsoft.com`; the same test refuses anything else.

## Independence

Some functions were copied from Smart Intune Backup & Recovery, then renamed. `Tools/PROVENANCE.json` lists them for the developers. The tool and its tests never read this file, nor anything of the other tool.

## Tests

```powershell
pwsh -File .\Tests\SmartM365-IntuneAssessmentDesign-RunTests.ps1
```

Pester 5 or later. `Safety.Tests.ps1` proves that no script holds write code, that the only network code is the GET function, and that this check detects one added on purpose. `CommandLine.Tests.ps1` runs a copy of the tool alone in an empty folder. With `IAD_OPENXML_SDK` set to the folder of the Open XML SDK, the generated files are validated too. `SmartM365-IntuneAssessmentDesign-OfficeCheck.ps1 -Office` opens them in Word and Excel.
