# Smart Intune Assessment & Design 1.0.0

First version. Not released yet.

Smart Intune Assessment & Design reads the Intune configuration of a tenant, compares it with Microsoft recommendations, proposes prioritized changes and writes the low-level design documents. It never changes a tenant.

## Content

- **Read only by its code**: one network function, GET only, on a closed list of addresses. The rights of the identity are read at sign-in; when some of them can change the tenant, a warning is shown. A test proves that no other network or write command is in the code.
- **59 types**: 41 Intune configuration types, 15 connectors and tenant states, and 3 Microsoft Entra types in an option that is off by default.
- **70 rules**, each with its Microsoft page, except 3 rules of the authors that have their own score. Data that was not read never gives "Compliant".
- **Recommendations** from P1 to P4, decisions, exceptions with an end date, score for each area.
- **Documents**: as-is LLD and target LLD (Word), list of changes (Excel), English or French, three levels of detail, optional anonymization. Each chapter and each type starts with a short description taken from Microsoft Learn; the scope and the sources are in the appendices. The files use the Smart365 theme, with a copyright line and a link to the site.
- **Window and command line**, with the same results. Demonstration with two fictitious tenants.
- **Optional import** of a backup of Smart Intune Backup & Recovery (backup format 1 to 3).
- **Encryption** of collections and assessments (AES-256-GCM), the default for production. Files without encryption are possible after a person read and accepted the risks.
- **Questions** about what Intune cannot say, such as an antivirus of another vendor. The answers change the results and are written in the documents.
- **Results in the Documents folder** by default, with a warning when it is synchronized.

## Checked

- Offline tests of every module, with fictitious data.
- Live read of a test tenant with a certificate: GET requests only.
- Live read of the same test tenant from the window, with a person who signs in: GET requests only.
- Live read of a production tenant from the command line: GET requests only.
- Word and Excel files validated with the Open XML SDK and opened in Office.

## Not checked

- Conditional Access, named locations and the MDM and MAM scopes on a real tenant: the test application does not have `Policy.Read.All`. The rules were tested with fictitious data built from the Microsoft documentation.
- The documents of a production tenant: written, not yet reviewed.

## Limits

See [README.md](../README.md) and [COVERAGE-MATRIX.md](COVERAGE-MATRIX.md).
