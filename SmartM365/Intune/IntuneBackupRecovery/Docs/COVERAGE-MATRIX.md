# Smart Intune Backup & Recovery - Coverage Matrix

Tool version: 1.1.0. The live tests were done with 0.3.0, then on 2026-12-25 and 2026-12-26 with the engine of 1.0.0, and on 2026-12-27 with the one of 1.1.0 for the app packages. Catalog version: 0.2.0. Validated levels: 21 types `Full`, 17 `Partial`, 3 `ExportOnly`, 0 `None`.

This matrix is the technical reference of the project. It lists, for every Intune object type, how it is exported, how it can be restored, what must be remapped and what cannot be recovered through Microsoft Graph.

A successful backup is not a successful restore, and a successful restore is not necessarily a working configuration. The matrix therefore separates three things:

- **Graph capability**: what the API allows (read, create, update, assign).
- **Functional limitations**: properties that are not exported or not restorable, references to remap, external dependencies, manual steps.
- **Validated support level**: what has really been tested end to end on a test tenant.

## Support levels

| Level | Meaning |
| --- | --- |
| **Full** | Backup and restore validated, post-restore validation returns Verified when no secret or external dependency is involved. |
| **Partial** | Backup complete, restore possible with documented limitations (secrets to re-enter, content to re-upload, references that need a manual mapping). Post-restore validation returns Partial with the list of known gaps. |
| **ExportOnly** | Backup only. The object is kept for documentation, comparison and manual rebuild; the tool never writes it. |
| **NotSupported** | Not exported in this version. |

Each type has a **target level** (what the design aims for) and a **validated level** (what tests proved). Until a type is validated, the tool treats it as **ExportOnly** for restore, whatever its target level. The validated level only changes after recorded restore tests on a test tenant that meet the criteria below. A successful creation alone never changes it. `ExportOnly` is the exception: it is about the backup only, so it needs no restore test.

## Validation criteria

Every criterion is checked on a test tenant, with fictitious objects only, by a dry run followed by the restore itself; a verification is a new read of the tenant, never a status of the journal. The evidence of each validated type is summarized in the catalog (`validationEvidence`), with the sign-in mode used.

`Partial`: all of the following.

| # | Criterion |
| --- | --- |
| P1 | A live backup reads at least one object of the type completely: properties, assignments, children and content files. |
| P2 | Creation in the test tenant (or, for a type restored for its assignments only, assignments written to an existing object): dry run first, only the previewed writes sent. |
| P3 | Post-restore validation `Verified`, or `Partial` with documented limitations only. |
| P4 | Idempotence: the same restore again writes nothing. |
| P5 | Rollback of what was written, verified by a new read of the tenant. |
| P6 | Every unexpected behaviour is fixed, with an offline test, or written in the known limitations. |
| P7 | No secret value in logs, reports, journals or evidence; the other objects of the tenant used by the test are unchanged. |

`Full`: `Partial`, plus all of the following.

| # | Criterion |
| --- | --- |
| F1 | Every operation that applies to the type passed: creation, update and back, assignments (Merge, then Replace), mapping to another tenant, idempotence, rollback of each operation, post-restore validation. |
| F2 | The main settings, subtypes and assignment forms of the type are covered. |
| F3 | Post-restore validation `Verified` for every test object without a secret or an external dependency. |
| F4 | Restore of a backup with foreign ids: every reference rewritten to the target ids, ambiguous and missing references blocked, mapping file honoured. |
| F5 | At least two distinct objects, and an interrupted run resumed without duplicate (once per adapter family). |
| F6 | No manual fix outside the documented steps. |

`ExportOnly`: a backup of a real tenant read at least one object of the type; what Graph does not return is written in the known limitations and shown by the tool; the plan blocks the type. For type 28 only, validation mode on a Test tenant opens the restore of assignments, not validated yet.

A later failure on a validated type lowers its level until the cause is fixed and the test passes again.

## Column Verified

It tells how the **backup** of the type was checked. The restore is in column **Validated**.

| Value | Meaning |
| --- | --- |
| Doc | From documentation, not yet verified |
| Endpoint | Endpoint answered live, export not verified with an object of this type |
| Gap | Read live, but Microsoft Graph does not return the whole content |
| Read | Export verified live with at least one object |

## Summary

API: `beta` means the type or a required part of it is only available in Graph beta. The tool uses beta for every Intune type to get complete objects; v1.0 is not enough for most of them.

| # | Domain | Type | Endpoint (under `https://graph.microsoft.com/beta`) | Adapter | Target | Validated | Verified |
| --- | --- | --- | --- | --- | --- | --- | --- |
| 1 | Shared | Scope tags | `/deviceManagement/roleScopeTags` | Generic | Full | Full | Read |
| 2 | Shared | Assignment filters | `/deviceManagement/assignmentFilters` | Generic | Full | Full | Read |
| 3 | Configuration | Device configuration profiles (templates) | `/deviceManagement/deviceConfigurations` | DeviceConfiguration | Partial | Partial | Read |
| 4 | Configuration | Settings Catalog policies | `/deviceManagement/configurationPolicies` | SettingsCatalog | Full | Partial | Read |
| 5 | Configuration | Administrative templates (ADMX) | `/deviceManagement/groupPolicyConfigurations` | AdminTemplates | Full | Full | Read |
| 6 | Configuration | Imported ADMX files | `/deviceManagement/groupPolicyUploadedDefinitionFiles` | Generic | ExportOnly | ExportOnly | Gap |
| 7 | Updates | Windows Update rings | `/deviceManagement/deviceConfigurations` (type `windowsUpdateForBusinessConfiguration`) | DeviceConfiguration | Full | Full | Read |
| 8 | Updates | Feature update profiles | `/deviceManagement/windowsFeatureUpdateProfiles` | Generic | Full | Full | Read |
| 9 | Updates | Quality update profiles (expedite) | `/deviceManagement/windowsQualityUpdateProfiles` | Generic | Full | Full | Read |
| 10 | Updates | Quality update policies (hotpatch) | `/deviceManagement/windowsQualityUpdatePolicies` | Generic | Full | Full | Read |
| 11 | Updates | Driver update profiles | `/deviceManagement/windowsDriverUpdateProfiles` | Generic | Full | Full | Read |
| 12 | Compliance | Compliance policies | `/deviceManagement/deviceCompliancePolicies` | Compliance | Full | Full | Read |
| 13 | Compliance | Settings Catalog compliance (Linux, newer platforms) | `/deviceManagement/compliancePolicies` | SettingsCatalog | Full | Partial | Read |
| 14 | Compliance | Compliance scripts | `/deviceManagement/deviceComplianceScripts` | Scripts | Full | Full | Read |
| 15 | Compliance | Notification message templates | `/deviceManagement/notificationMessageTemplates` | Generic + children | Full | Full | Read |
| 16 | Endpoint security | Settings Catalog based (templateReference) | `/deviceManagement/configurationPolicies` | SettingsCatalog | Full / Partial (EDR) | Partial | Read |
| 17 | Endpoint security | Legacy intents and baselines | `/deviceManagement/intents` | EndpointSecurityIntents | Partial | Partial | Read |
| 18 | Scripts | Windows PowerShell scripts | `/deviceManagement/deviceManagementScripts` | Scripts | Full | Full | Read |
| 19 | Scripts | macOS shell scripts | `/deviceManagement/deviceShellScripts` | Scripts | Full | Full | Read |
| 20 | Scripts | Remediations | `/deviceManagement/deviceHealthScripts` | Scripts | Full | Full | Read |
| 21 | Scripts | macOS custom attributes | `/deviceManagement/deviceCustomAttributeShellScripts` | Scripts | Full | Full | Read |
| 22 | Enrollment | Windows Autopilot deployment profiles | `/deviceManagement/windowsAutopilotDeploymentProfiles` | Autopilot | Full | Full | Read |
| 23 | Enrollment | Autopilot device preparation policies | `/deviceManagement/configurationPolicies` (template family `enrollmentConfiguration`) | SettingsCatalog | Partial | Partial | Endpoint |
| 24 | Enrollment | Enrollment Status Page | `/deviceManagement/deviceEnrollmentConfigurations` (type `windows10EnrollmentCompletionPageConfiguration`) | EnrollmentConfiguration | Partial | Partial | Read |
| 25 | Apps | App categories | `/deviceAppManagement/mobileAppCategories` | Generic | Full | Full | Read |
| 26 | Apps | Apps without content (Store new, web, Microsoft 365 Apps, Edge, store links) | `/deviceAppManagement/mobileApps` | Apps | Full | Partial | Read |
| 27 | Apps | Apps with content (Win32, MSI, MSIX, LOB iOS/Android/macOS) | `/deviceAppManagement/mobileApps` | Apps | Partial (assignments, creation with the saved package) | Partial | Read |
| 28 | Apps | Apps synced from a store account (VPP, managed Google Play) | `/deviceAppManagement/mobileApps` | Apps | ExportOnly | ExportOnly | Read |
| 29 | Apps | App protection policies (iOS, Android, Windows MAM) | `/deviceAppManagement/iosManagedAppProtections`, `androidManagedAppProtections`, `windowsManagedAppProtections` | AppProtection | Full | Full | Read |
| 30 | Apps | App configuration, managed devices | `/deviceAppManagement/mobileAppConfigurations` | AppConfiguration | Partial | Partial | Read |
| 31 | Apps | App configuration, managed apps | `/deviceAppManagement/targetedManagedAppConfigurations` | AppProtection | Full | Full | Read |
| 32 | Apps | Windows Information Protection (deprecated) | `/deviceAppManagement/windowsInformationProtectionPolicies`, `mdmWindowsInformationProtectionPolicies` | Generic | ExportOnly | ExportOnly | Read |
| 33 | Tenant | Intune roles and role assignments | `/deviceManagement/roleDefinitions`, `roleAssignments` | Roles | Partial (built-in roles never restored) | Partial | Read |
| 34 | Tenant | Company portal branding | `/deviceManagement/intuneBrandingProfiles` | CompanyPortal | Partial (default profile never restored) | Partial | Read |
| 35 | Tenant | Terms and conditions | `/deviceManagement/termsAndConditions` | Generic | Full | Full | Read |
| 36 | Tenant | Policy sets | `/deviceAppManagement/policySets` | PolicySet | Partial | Partial | Read |
| 37 | Enrollment | Device categories | `/deviceManagement/deviceCategories` | Generic | Full | Full | Read |
| 38 | Enrollment | Enrollment restrictions (platform, device limit) | `/deviceManagement/deviceEnrollmentConfigurations` (types `deviceEnrollmentLimitConfiguration`, `deviceEnrollmentPlatformRestriction...`) | EnrollmentConfiguration | Partial (default restrictions never restored) | Partial | Read |
| 39 | Enrollment | Other enrollment settings (Windows Hello for Business, Windows restore, others) | `/deviceManagement/deviceEnrollmentConfigurations` (every other type) | EnrollmentConfiguration | Partial (default settings never restored) | Partial | Read |
| 40 | Tenant | Intune tenant settings and device cleanup rules | `/deviceManagement/settings`, `managedDeviceCleanupRules` | Generic | Partial (tenant settings never restored) | Partial | Read |
| 41 | Configuration | Reusable settings | `/deviceManagement/reusablePolicySettings` | ReusableSetting | Full | Partial | Read |

### Not in v1

| Type | Planned | Reason |
| --- | --- | --- |
| Restore of the settings that apply to the whole tenant: built-in roles (33), default company portal profile (34), default enrollment restrictions and settings (38, 39), tenant settings (40) | NotSupported | They are saved; a wrong value reaches every user or device. Set them by hand from the backup. |
| Apple ADE profiles, VPP tokens, APNs certificate, Android Enterprise binding | NotSupported | Tenant-bound tokens and certificates; must be configured manually in each tenant. |
| Connectors (Defender for Endpoint, NDES, Jamf, partner compliance, Mobile Threat Defense) | NotSupported | External services; documented as external dependency of the objects that use them. |
| Autopilot device identities (hardware hashes) | NotSupported | Device inventory, not configuration. |

## Per-type details

Columns used in each card:

- **Export**: how the full object is read (expands, per-item reads, content download).
- **Restore**: how the object is recreated or updated.
- **Assignments**: how assignments are read and written.
- **References to remap**: IDs inside the object that point to other objects. Group references live in assignments and are listed only when they also appear in the object body.
- **Not exported**: values Graph never returns.
- **Not restorable**: values that are exported but cannot be written back, or are ignored on write.
- **External dependencies**: what must already exist in the target tenant.
- **Manual intervention**: what the administrator must do after restore.
- **Permissions**: delegated or application permission for read / write.

Properties removed before any create or update, for every type: `id`, `createdDateTime`, `lastModifiedDateTime`, `version`, `@odata.context`, navigation properties returned by `$expand`, and type-specific read-only properties listed in the catalog. They are also ignored by post-restore validation.

---

### 1. Scope tags

- **Export**: list, then `GET /roleScopeTags/{id}?$expand=assignments`.
- **Restore**: `POST /roleScopeTags`. Match key: `displayName`.
- **Assignments**: scope tag auto-assignment to groups (`/roleScopeTags/{id}/assign`).
- **References to remap**: none in the body. Every other object refers to scope tags through `roleScopeTagIds`; scope tags are restored first.
- **Not restorable**: built-in tag `Default` (id `0`, `isBuiltIn = true`): never created, mapped to `0`.
- **Permissions**: `DeviceManagementRBAC.Read.All` / `DeviceManagementRBAC.ReadWrite.All`.

### 2. Assignment filters

- **Export**: list `GET /assignmentFilters`.
- **Restore**: `POST /assignmentFilters`. Match key: `displayName` + `platform`.
- **References to remap**: `roleScopeTags`.
- **Functional limitation**: the rule syntax can reference device names, models or enrollment profile names that do not exist in the target tenant; Graph accepts the rule but it will match nothing. Reported as a warning, not detected automatically.
- **Limitation**: the update and its rollback were tested on Windows and iOS device filters only.
- **Beta only**: yes.
- **Permissions**: `DeviceManagementConfiguration.Read.All` / `DeviceManagementConfiguration.ReadWrite.All`.
- **Target level**: Full. **Validated level**: Full since 1.0.0.

### 3. Device configuration profiles (template based)

Covers all `deviceConfiguration` subtypes: device restrictions, custom OMA-URI, Wi-Fi, VPN, email, certificates (trusted root, SCEP, PKCS, imported PKCS), kiosk, Defender legacy, iOS/macOS custom profiles (`.mobileconfig`), Android Enterprise profiles, etc.

- **Export**: list, then `GET /deviceConfigurations/{id}?$expand=assignments`. Encrypted OMA-URI values are not exported: they are recorded as missing secrets. The opt-in **Include secrets** option (off by default, encrypted backup required) reads them with `GET /deviceConfigurations/{id}/getOmaSettingPlainTextValue(secretReferenceValueId='...')` (beta), when Graph returns them: it asks for `DeviceManagementConfiguration.ReadWrite.All`, and refuses a sign-in that has only the read permission (HTTP 403).
- **Restore**: `POST /deviceConfigurations` with the full `@odata.type`. Match key: `displayName` + `@odata.type`. Certificate profiles that reference a trusted root use a navigation reference (`rootCertificate@odata.bind` or equivalent for each subtype), set after the trusted root profile is created.
- **Assignments**: `POST /deviceConfigurations/{id}/assign`.
- **References to remap**: trusted root certificate profile (SCEP, PKCS, Wi-Fi/VPN EAP server validation), identity certificate profile (Wi-Fi, VPN), `roleScopeTagIds`, app IDs in some kiosk and Android Enterprise profiles.
- **Certificate links read**: only the subtypes listed in the catalog (`navigationReferences`: SCEP and enterprise Wi-Fi of some platforms). For VPN, wired and other Wi-Fi or SCEP subtypes the backup warns and the plan shows a limitation.
- **Not exported**: Wi-Fi pre-shared keys, VPN shared secrets, imported PKCS certificate private data and passwords in several subtypes (returned as null).
- **Not restorable**: per-device status, deprecated subtypes that Intune no longer allows to create (for example some Windows 8.1 and Windows Phone profiles): reported as Failed with the Graph error, kept ExportOnly.
- **External dependencies**: certificate connector and certification authority for SCEP/PKCS; NDES URL valid for the target.
- **Manual intervention**: re-enter secrets; check SCEP server URLs and subject name formats for the target.
- **Target level**: Partial (secrets and certificate infrastructure). Subtypes without secrets or certificate references are expected to reach Full.
- **Permissions**: `DeviceManagementConfiguration.Read.All` / `DeviceManagementConfiguration.ReadWrite.All`.

### 4. Settings Catalog policies

- **Export**: list, then `GET /configurationPolicies/{id}?$expand=settings,assignments`. Settings are paginated for large policies: follow `@odata.nextLink` on `/configurationPolicies/{id}/settings`.
- **Restore**: `POST /configurationPolicies` with `name`, `description`, `platforms`, `technologies`, `roleScopeTagIds`, `templateReference` and the full `settings` array in one request. Update: `PUT /configurationPolicies/{id}` with the whole object (partial PATCH of settings is not supported).
- **Assignments**: `POST /configurationPolicies/{id}/assign`.
- **References to remap**: `roleScopeTagIds`; setting values that hold the id of a reusable setting (type 41), mapped to the one of the target; `templateReference.templateId` must exist in the target: checked by the plan, blocked when absent.
- **Not exported**: secret settings (`deviceManagementConfigurationSecretSettingValue`) are returned with `valueState = encryptedValueToken` or `notEncrypted` without value depending on the setting.
- **Not restorable**: settings whose definition no longer exists in the target catalog (removed or renamed by Microsoft). Detected before restore by checking `settingDefinitionId` against `/configurationSettings` in the target.
- **Manual intervention**: re-enter secret settings.
- **Target level**: Full (Partial for policies that contain secret settings).
- **Permissions**: `DeviceManagementConfiguration.Read.All` / `DeviceManagementConfiguration.ReadWrite.All`.

### 5. Administrative templates (ADMX)

- **Export**: list, then `GET /groupPolicyConfigurations/{id}/definitionValues?$expand=definition($select=id,classType,displayName,categoryPath)` and, for each definition value, `GET .../definitionValues/{valueId}/presentationValues?$expand=presentation` (catalog `perItem`). Graph refuses a nested `$expand` on the definitionValues collection (HTTP 400, depth 1 at most; test tenant, 2026-12-21).
- **Restore**: `POST /groupPolicyConfigurations` (name, description, scope tags), then `POST /groupPolicyConfigurations/{id}/updateDefinitionValues` with `added` items that bind `definition@odata.bind` and `presentation@odata.bind`. Update: a definition already set in the target goes in `updated` with the id of its value and of its presentation values, a definition the backup does not have in `deletedIds`; Intune answers HTTP 400 when one request deletes and adds the same definition (test tenant, 2026-12-22).
- **Assignments**: `POST /groupPolicyConfigurations/{id}/assign`.
- **References to remap**: `groupPolicyDefinition` and `groupPolicyPresentation` IDs. Built-in definitions have the same IDs in every tenant; definitions from imported ADMX files (type 6) have tenant-specific IDs and **are not remapped**: the plan blocks the policy when the target does not know the source ID.
- **External dependencies**: a policy that uses an imported ADMX is not validated, also when the same ADMX is imported in the target.
- **Target level**: Full for built-in ADMX, Partial when imported ADMX are used.
- **Permissions**: `DeviceManagementConfiguration.Read.All` / `DeviceManagementConfiguration.ReadWrite.All`.

### 6. Imported ADMX files

- **Export**: `GET /groupPolicyUploadedDefinitionFiles` and the item read: metadata only (file name, namespace, prefix, default language, status, revision). Graph returns `content` and `groupPolicyUploadedLanguageFiles` as null, also with `$select=content,groupPolicyUploadedLanguageFiles`; the properties are written on upload but never read back. The ADMX and ADML files are therefore **not** in the backup: each object is saved with the known limitation "ADMX file content not returned by Microsoft Graph: keep the original ADMX file separately" (and the same for ADML), the backup status is at best `CompletedWithWarnings`, never `Complete`. If Graph ever returns the content, it is saved as `.admx` and `.adml` side files.
- **Restore**: not in v1 (upload is asynchronous and order-sensitive with dependent ADMX). The administrator keeps the original ADMX/ADML files outside the tool and imports them manually; the backup only documents which files were imported.
- **Target level**: ExportOnly (v2 candidate for Full).

### 7. Windows Update rings

- Same endpoint and behaviour as type 3, subtype `windowsUpdateForBusinessConfiguration`. Shown as its own category in the GUI.
- **Not restorable**: ring state actions (pause, uninstall, extend) are device-time actions, not configuration.
- **Target level**: Full. **Validated level**: Full since 2026-12-22.

### 8. Feature update profiles

- **Export**: `GET /windowsFeatureUpdateProfiles/{id}?$expand=assignments`.
- **Restore**: `POST /windowsFeatureUpdateProfiles`. `featureUpdateVersion` must still be offered by Microsoft: the plan reads `GET /deviceManagement/windowsUpdateCatalogItems` in the target and blocks a version that is no longer offered, or a catalog that cannot be read, unless the target profile already uses this version. A version that Intune would still accept but that the catalog does not list is blocked too: create that profile by hand. Checked on the test tenant by a dry run (2026-12-25): an offered version is planned, a withdrawn one is blocked; the case of a target profile that already uses the version was tested offline only, because Intune refuses to create a profile with a withdrawn version (HTTP 400, Unsupported feature update version).
- **Assignments**: `POST /windowsFeatureUpdateProfiles/{id}/assign`. An assignment to all devices is blocked before any write: Intune refuses it for this type (HTTP 400, test tenant 2026-12-22). Groups are accepted. Microsoft lists assignment filters as not supported for this type: an assignment with a filter was not tested.
- **External dependencies**: Windows Autopatch / WUfB deployment service licensing and the data processor setting in the target tenant.
- **Beta only**: yes.
- **Target level**: Full.

### 9. Quality update profiles (expedite)

- Same pattern as type 8 on `/windowsQualityUpdateProfiles`. The expedited release (`expeditedUpdateSettings.qualityUpdateRelease`) must still be available: the plan reads `GET /deviceManagement/windowsUpdateCatalogItems` in the target and blocks a release that is no longer offered as an expedited update, or a catalog that cannot be read. A release removed from the Microsoft catalog was blocked as expected in a dry run on the test tenant (2026-12-25). Not tested on a real tenant: a device that receives the expedited update.
- **Beta only**: yes. **Target level**: Full. **Validated level**: Full since 2026-12-25.

### 10. Quality update policies (hotpatch)

- Same pattern on `/windowsQualityUpdatePolicies`.
- **Beta only**: yes. **Target level**: Full. The endpoint is recent.
- **Assignments**: An assignment to all devices is blocked before any write: Intune refuses it for this type (HTTP 400, test tenant 2026-12-22). Groups are accepted. An assignment with a filter is blocked before any write: Intune accepts the filter but does not keep it, so the whole group would be targeted (test tenant 2026-12-22).

### 11. Driver update profiles

- **Export**: `GET /windowsDriverUpdateProfiles/{id}?$expand=assignments`, plus `driverInventories` for documentation.
- **Restore**: profile only (`approvalType`, `deploymentDeferralInDays`).
- **Assignments**: An assignment to all devices is blocked before any write: Intune refuses it for this type (HTTP 400, test tenant 2026-12-22). Groups are accepted. An assignment with a filter is blocked before any write: Intune accepts the filter but does not keep it, so the whole group would be targeted (test tenant 2026-12-22).
- **Not restorable**: driver approvals and inventories depend on the devices of the source tenant.
- **Manual intervention**: approve drivers again in the target when the profile uses manual approval.
- **Beta only**: yes. **Target level**: Full for the profile, driver approvals excluded. **Validated level**: Full since 2026-12-25.

### 12. Compliance policies

- **Export**: `GET /deviceCompliancePolicies/{id}?$expand=scheduledActionsForRule($expand=scheduledActionConfigurations),assignments`.
- **Restore**: `POST /deviceCompliancePolicies` with `scheduledActionsForRule` in the body (the block action is mandatory at creation). Update: PATCH of the policy, then `POST /deviceCompliancePolicies/{id}/scheduleActionsForRules` for actions.
- **Assignments**: `POST /deviceCompliancePolicies/{id}/assign`.
- **References to remap**: `notificationTemplateId` in scheduled action configurations (type 15), `notificationMessageCCList` (group IDs), `deviceCompliancePolicyScript.deviceComplianceScriptId` (type 14), `roleScopeTagIds`.
- **External dependencies**: Mobile Threat Defense connector when the policy requires a threat level.
- **Notify action**: a policy and its message template were created together in the test tenant from a backup of another tenant, and the policy refers to the new template (2026-12-25). When the template is missing in the target and not selected, the policy is blocked before any write.
- **Limitation**: not tested on a real tenant: Android and macOS policies, and the delivery of the notification e-mail.
- **Target level**: Full. **Validated level**: Full since 2026-12-25, with the limitation above.
- **Permissions**: `DeviceManagementConfiguration.Read.All` / `DeviceManagementConfiguration.ReadWrite.All`.

### 13. Settings Catalog compliance

- Same behaviour as type 4 on `/compliancePolicies`, with `scheduledActionsForRule` expanded and restored (the name `scheduledActionDefinitions` used before 0.3.0 is not a property: HTTP 400 on the test tenant, 2026-12-21).
- **References to remap**: the discovery script of a Linux custom compliance policy is a reusable setting (type 41): the policy gets the id of the target (test tenant, 2026-12-26).
- **Beta only**: yes. **Target level**: Full.

### 14. Compliance scripts

- **Export**: list, then `GET /deviceComplianceScripts/{id}` (`detectionScriptContent` is only returned per item).
- **Restore**: `POST /deviceComplianceScripts`.
- **Assignments**: none (used through compliance policies).
- **Limitation**: a script with signature check enforced was not tested.
- **Target level**: Full. **Validated level**: Full since 2026-12-22.

### 15. Notification message templates

- **Export**: `GET /notificationMessageTemplates/{id}?$expand=localizedNotificationMessages`.
- **Restore**: `POST /notificationMessageTemplates`, then one `POST .../localizedNotificationMessages` per language. `defaultLocale` is never sent, nor `locale` in the update of a translation: Intune refuses both (HTTP 400). Translations are created and updated: a restore or a rollback never deletes a translation. Intune does not keep the description.
- **Not restorable**: `brandingOptions` that depend on the target company portal branding render with the target branding.
- **Default language**: Intune refuses to take the default flag off a translation (HTTP 400, test tenant, 2026-12-25). The new default language is written first, and an update never sends `isDefault` as false: Intune clears the old one itself. The flag is still compared after the write. The change and its rollback were verified on the test tenant the same day.
- **Target level**: Full. **Validated level**: Full since 2026-12-25, with the limitations above.

### 16. Endpoint security, Settings Catalog based

Antivirus, firewall, firewall rules, disk encryption, attack surface reduction, account protection, EDR, LAPS, app control for business and newer security baselines all use `/configurationPolicies` with a `templateReference`.

- Same export and restore as type 4. `templateReference.templateId` must exist in the target. The plan checks it and blocks the policy when it is absent.
- **External dependencies**: EDR onboarding uses the Defender for Endpoint connector of the target tenant (`auto from connector`); a policy that embeds an onboarding blob from the source tenant must not be restored as-is: the adapter flags it and switches to connector mode only if the administrator confirms.
- **Target level**: Full; EDR onboarding Partial.

### 17. Endpoint security legacy intents and baselines

- **Export**: list, then `GET /intents/{id}/settings` and `/assignments`; the policy holds the id of its template (`templateId`). The categories are not read: Graph has no such request (HTTP 400, test tenant 2026-12-25), and a restore does not need them.
- **Restore**: `POST /templates/{templateId}/createInstance` with `settingsDelta`. The plan does not check the template: when it is retired or missing in the target, Intune is expected to refuse the creation (not tested on a real tenant). Since March 2025 Microsoft no longer creates endpoint security policies for Windows with intents; security baselines can still be created.
- **Update**: PATCH of the name, the description and the scope tags, then `POST /intents/{id}/updateSettings` with the settings of the backup. A setting that exists only in the target is not removed.
- **Assignments**: `POST /intents/{id}/assign`.
- **Not restorable**: intents whose template has been retired by Microsoft (migration to Settings Catalog templates). Graph may still allow reading them in the source.
- **Validated on the test tenant** (2026-12-25) with two templates (Microsoft Edge baseline, 17 settings; Windows 365 baseline, 272 settings): creation from another tenant, update, assignments (Merge, Replace), rollback of each, creation again from the real backup. Not tested on a real tenant: other templates.
- **Target level**: Partial.

### 18. Windows PowerShell scripts

- **Export**: list, then `GET /deviceManagementScripts/{id}` (`scriptContent` base64 only per item), stored also as a `.ps1` file.
- **Restore**: `POST /deviceManagementScripts` with `scriptContent`, `runAsAccount`, `enforceSignatureCheck`, `runAs32Bit`.
- **Assignments**: `POST /deviceManagementScripts/{id}/assign` with `deviceManagementScriptAssignments`. Microsoft lists assignment filters as not supported for this type: an assignment with a filter was not tested.
- **Functional limitation**: a script signed with a certificate trusted only in the source tenant fails on devices when `enforceSignatureCheck` is true. Reported as a warning.
- **Permissions**: `DeviceManagementScripts.Read.All` / `DeviceManagementScripts.ReadWrite.All` (accept `DeviceManagementConfiguration.*` when the tenant consented to it).
- **Target level**: Full.

### 19. macOS shell scripts

- Same pattern as type 18 on `/deviceShellScripts` (`.sh` file kept). **Target level**: Full.
- **Assignments**: Microsoft lists assignment filters as not supported for this type: an assignment with a filter was not tested.

### 20. Remediations

- **Export**: `GET /deviceHealthScripts/{id}` for `detectionScriptContent` and `remediationScriptContent`, plus `assignments` (they hold `runSchedule`).
- **Restore**: `POST /deviceHealthScripts`; assignments through `POST /deviceHealthScripts/{id}/assign` with `deviceHealthScriptAssignments` and their `runSchedule`.
- **Not restorable**: Microsoft-published scripts (`isGlobalScript = true`): ExportOnly.
- **External dependencies**: target tenant licensing that allows remediations.
- **Target level**: Full. **Validated level**: Full since 2026-12-22, with the limitation below.
- **Limitation**: Intune returns `runRemediationScript = false` whatever is sent. A restore that asks for `true` ends `Failed`; the difference is never ignored.

### 21. macOS custom attributes

- Same pattern as type 18 on `/deviceCustomAttributeShellScripts` (`customAttributeName`, `customAttributeType`). **Target level**: Full. **Validated level**: Full since 2026-12-22. Assignment filters: not supported by Microsoft for macOS scripts, not tested.

### 22. Windows Autopilot deployment profiles

- **Export**: `GET /windowsAutopilotDeploymentProfiles/{id}?$expand=assignments`.
- **Restore**: `POST /windowsAutopilotDeploymentProfiles`. A name or a description with a hyphen is blocked in the plan, and `managementServiceAppId` is sent on creation only: Intune refuses both (HTTP 400). An assigned profile cannot be deleted: the rollback of its creation first removes the assignments made by the restore, and stops without writing when it finds any other one. Assignments: one `POST /windowsAutopilotDeploymentProfiles/{id}/assignments` per target (no bulk `assign` action).
- **Functional limitation**: `deviceNameTemplate`, `language` and hybrid join settings are restored as-is; hybrid join also needs an Intune Connector for Active Directory and a Domain Join profile (type 3) in the target. Turning `preprovisioningAllowed` on by an update is refused by Intune. Not tested on a real tenant: a device that receives the profile, several profiles in one run, resume after an interruption (tested offline; the same restore code was interrupted and resumed on a real tenant with other types).
- **Target level**: Full. **Validated level**: Full since 2026-12-25.

### 23. Autopilot device preparation policies

- Settings Catalog policy (type 4 behaviour).
- **References to remap**: the device security group used for enrollment time grouping, which must be owned by the Intune Provisioning Client service principal in the target; allowed apps and scripts referenced by ID.
- **Not mapped**: a policy that holds the id of an app, a script or a group is blocked before any write to another tenant. In the same tenant the ids are sent as saved, and the plan says so.
- **Device group**: not in the backup and not restored; the backup and the plan say so. Microsoft returns it only to a POST request (`retrieveEnrollmentTimeDeviceMembershipTarget`), which a backup never sends.
- **Manual intervention**: create or check the device group and its owner in the target.
- **Allowed apps and scripts**: checked on the test tenant on 2026-12-25 with a policy made in the Intune admin center: backed up, copied in the same tenant with the same ids, read back, copy deleted. An app is saved as a text that holds its id and its type (`{"id":"...","type":"#microsoft.graph.win32LobApp"}`), a script as its id alone.
- **Not tested on a real tenant**: a device that receives the policy.
- **Target level**: Partial. **Validated level**: Partial since 2026-12-25.

### 24. Enrollment Status Page

- **Export**: `GET /deviceEnrollmentConfigurations?$filter=...` limited to `windows10EnrollmentCompletionPageConfiguration`, with `assignments`.
- **Restore**: `POST /deviceEnrollmentConfigurations`, then `POST /deviceEnrollmentConfigurations/{id}/setPriority`. Assignments: `POST /deviceEnrollmentConfigurations/{id}/assign` with `enrollmentConfigurationAssignments`.
- **References to remap**: `selectedMobileAppIds` (blocking apps, type 26/27), `roleScopeTagIds`.
- **Not restorable**: the default ESP (priority 0) is never created: only updated, and only in modes that allow updates.
- **Exclusion assignments refused**: Intune accepts an exclusion on this type but stores it as an included group (test tenant, 2026-12-22). A page whose backup holds an exclusion is Blocked before any write (catalog `restore.assign.refusedTargets`).
- **Validated on the test tenant** (2026-12-25) with a blocking app (Win32) mapped by its name; blocked when the app is missing. The default page was not updated on a real tenant.
- **Target level**: Partial (depends on the apps being restored first).

### 25. App categories

- **Export**: `GET /mobileAppCategories`. **Restore**: `POST /mobileAppCategories` for non built-in categories. Match key: `displayName`. **Target level**: Full. **Validated level**: Full since 2026-12-22.

### 26. Apps without content

`winGetApp` (Microsoft Store new), `webApp`, `windowsWebApp`, `officeSuiteApp` (Microsoft 365 Apps), `windowsMicrosoftEdgeApp`, `macOSMicrosoftEdgeApp`, store links (`iosStoreApp`, `androidStoreApp`), built-in app references.

- **Export**: list with `$filter` excluding store-synced types, then `GET /mobileApps/{id}?$expand=categories,assignments` (gets `largeIcon`), plus `/relationships` (dependencies and supersedence).
- **Restore**: `POST /mobileApps` with the full `@odata.type`; categories through `$ref`; relationships after all apps exist (`POST /mobileApps/{id}/updateRelationships`). The dry run lists this request only when the relationships of the target differ from the backup; those that are only in the target are kept. Tested offline only.
- **Assignments**: `POST /mobileApps/{id}/assign` (intent, settings, filters).
- **References to remap**: categories, dependency and supersedence app IDs, `roleScopeTagIds`.
- **Not restorable**: `winGetApp` creation is asynchronous (publishing state); the adapter waits for `publishingState = published` before assignment.
- **Permissions**: `DeviceManagementApps.Read.All` / `DeviceManagementApps.ReadWrite.All`.
- **Target level**: Full.

### 27. Apps with content

`win32LobApp`, `windowsMobileMSI`, `windowsUniversalAppX`, `macOSLobApp`, `macOSPkgApp`, `macOSDmgApp`, `iosLobApp`, `androidLobApp`, `managedAndroidLobApp`, `managedIOSLobApp`.

- **Export**: as type 26, plus detection and requirement rules (including script content), return codes and MSI information. Graph gives the content only encrypted, without its key.
- **Package (option Save the packages of the apps, `-IncludePackages`)**: the original file that you provide is kept, encrypted, next to the backups: `.intunewin`, MSI, MSIX or APPX, PKG, DMG, IPA, APK. A Win32 package is recognized by its content; the other files by the identity written in them and their exact size; a DMG, and a PKG that does not name the main app, by their file name and exact size only. Not supported: `managedAndroidLobApp`, `managedIOSLobApp`, an MSIX with dependency packages.
- **Restore without a package**: assignments only, on an app that already exists in the target (matched by name and type). Rebuild a missing app by hand, then use **Restore Assignments Only**.
- **Restore with the saved package**: an app missing in the target is created, its file is sent and published, then its categories, assignments and relationships are restored. The package is checked completely before anything is written.
- **Always**: without a saved package, the app is never created. An app that already exists is never updated nor deleted, and its content is never changed: only its assignments are restored. The catalog check refuses any other operation for these apps, whatever the support level, before anything is run; only the complete check of a saved package opens the creation, for this app and in memory.
- **Assignments, test tenant**: the app must be published first. When an assignment of the backup has restart settings and the target app does not allow them (restarts suppressed), Intune refuses the whole request (HTTP 400) and nothing is changed.
- **Tested on the test tenant (2026-12-27)**: backup, creation and rollback for each kind of file, several apps in one run, upload interrupted then resumed (Win32, MSI, MSIX, PKG, iOS). Not validated on a real tenant: restart settings on an app that allows them, install and deadline times, the uninstall intent, an exclude filter, genuine files of publishers (the tests used small fictitious ones), and the installation of the app on a device.
- **Target level**: Partial. **Validated level**: Partial, since 2026-12-24 for the assignments and since 2026-12-27 for the creation with the saved package.

### 28. Store-synced apps

`iosVppApp`, `macOsVppApp`, `androidManagedStoreApp`, `androidManagedStoreWebApp`, Microsoft Store for Business legacy apps.

- **Export**: metadata and assignments.
- **Restore**: assignments only (`allowedActions = AssignOnly`, `update = None`, assign action `mobileAppAssignments`). The app itself is never created or updated: it comes from the sync of a store account bound to the tenant. An app absent from the target is Blocked with the reason; Copy is refused.
- **Manual intervention**: approve or purchase the apps in the target store account and let the sync run, then restore with `AssignmentsOnly` (or `MissingAndUpdate`, which applies only the assignments) to the synced apps, matched by bundle ID, package ID or name.
- **References to remap**: groups and filters of the assignments; `settings.vpnConfigurationId` (VPN profile of an iOS app assignment) is rewritten only when the profile is mapped, otherwise the assignment is skipped and reported. Licenses are not restored.
- **Target level**: ExportOnly for the app; assignments restorable (not validated on a real tenant).

### 29. App protection policies

- **Export**: per platform `GET /{platform}ManagedAppProtections/{id}?$expand=apps,assignments`.
- **Restore**: `POST /{platform}ManagedAppProtections`, then `POST .../{id}/targetApps` with the protected apps (public apps are identified by bundle/package ID, same in every tenant).
- **Assignments**: `POST .../{id}/assign` (user groups).
- **Not exported**: deployment summary and per-user status.
- **Tested on a test tenant**: iOS, Android and Windows policies. **Not tested**: assignment to all users; managed app filter other than Android with the include type.
- **Target level**: Full. **Validated level**: Full since 2026-12-23.

### 30. App configuration, managed devices

- **Export**: `GET /mobileAppConfigurations/{id}?$expand=assignments`, including `payloadJson` (Android) or `settings` / `encodedSettingXml` (iOS).
- **Restore**: `POST /mobileAppConfigurations`.
- **References to remap**: `targetedMobileApps` (app IDs: the target app must exist: a public store app, type 26, is enough; store-synced apps must be synced first), `roleScopeTagIds`.
- **Not exported**: some Android Enterprise permission and connected-apps settings tied to the managed Google Play account.
- **Validated on the test tenant**: iOS, key and value form (2026-12-23) and XML form (`encodedSettingXml`, 2026-12-25). **Not tested**: Android, the effect on a real device.
- **Target level**: Partial. **Validated level**: Partial since 2026-12-23.

### 31. App configuration, managed apps

- **Export**: `GET /targetedManagedAppConfigurations/{id}?$expand=apps,assignments`.
- **Restore**: `POST /targetedManagedAppConfigurations`, then `POST .../{id}/targetApps`.
- **Not tested**: assignment to all users; managed app filter other than iOS with the include type.
- **Target level**: Full. **Validated level**: Full since 2026-12-22.

### 32. Windows Information Protection

- Retired by Microsoft. Export kept for documentation, never restored. Checked on the test tenant with one policy (2026-12-25): every field is saved, except `@odata.type` that Microsoft does not return. **Target level**: ExportOnly.

### 33. Intune roles and role assignments

- **Export**: `GET /roleDefinitions`, `GET /roleDefinitions/{id}/roleAssignments`, then `GET /roleAssignments/{id}` for each one: the list of a role does not give the members nor the scope tags. When one assignment cannot be read, the role is reported as failed, never saved as whole. Group names are saved. Checked on the test tenant with ten built-in roles and one custom role with its assignment (2026-12-25).
- **Restore**: a custom role is created, then each of its assignments, with the groups and the scope tags of the target. When one group is missing, the whole role is blocked. It is blocked too when a group of the target has the same name but other properties (mail nickname, type), until the mapping file names it. The plan lists the member groups of the target with their ids. An update writes the name, the description, the scope tags and the permissions; the assignments of an existing role are never changed, because they decide who is an administrator: the report says when they differ. The plan shows a note for each role it writes. Built-in roles are never written; the plan says how many of their assignments are left out.
- **Rollback**: the journal holds the ids of the assignments the run created. The rollback deletes these ones, then the role. When the role holds any other assignment, nothing is deleted.
- **Tested on the test tenant** (2026-12-26): creation with one assignment (empty groups), update, rollbacks, creation again from the real backup.
- **Not exported**: Microsoft Entra roles (for example Intune Administrator), Windows Autopatch roles, Windows 365 roles.
- **Target level**: Partial. **Validated level**: Partial since 2026-12-26.

### 34. Company portal branding

- **Export**: list, then a read by id for the images; assignments. The name shown by the tool is the profile name (`profileName`); `displayName` is the organization name the users see.
- **Restore**: `POST`, then a `PATCH` with the four values that Intune replaces, `PATCH`, `assign`. Test tenant, 2026-12-25 and 2026-12-26: at the creation Intune ignores `companyPortalBlockedActions`, `isRemoveDeviceDisabled`, `isFactoryResetDisabled` and `showConfigurationManagerApps`; an update then keeps them, but not an empty list of blocked actions: the report says so; `disableClientTelemetry` cannot be patched (HTTP 400). The default profile is never restored: users of the whole tenant see it.
- **Assignments**: a signed-in administrator is needed (validated on the test tenant, 2026-12-26). Intune refuses them to an application (HTTP 500); the other route of the documentation does not exist. An empty assignment filter is not sent.
- **Target level**: Partial. **Validated level**: Partial since 2026-12-26.

### 35. Terms and conditions

- **Export**: list and assignments. The acceptances of the users are not saved.
- **Restore**: `POST`, `PATCH`, then assignments created one by one. The version number is sent on create (Intune answered HTTP 400 to a creation without it, test tenant, 2026-12-25) and left out of an update.
- **Not tested**: the effect of an update on the acceptances of the users.
- **Target level**: Full for the terms, acceptances excluded. **Validated level**: Full since 2026-12-25.

### 36. Policy sets

- **Export**: list, read by id with `$expand=items`, then with `$expand=assignments`: Graph has no route for the assignments alone (HTTP 400, test tenant, 2026-12-25). The items hold the ids of other objects: each one is saved as a reference with its kind.
- **Restore**: `POST` with the items, then the `update` action for the assignments. `PATCH`, then `update` with the added, changed and removed items. The item type is not sent: Intune finds it itself and answers HTTP 400 when it is given. The policy set is blocked when one of its objects is missing, when an item has an unknown kind, or when the backup was made before the references of the items were saved.
- **Tested on the test tenant** (2026-12-26): items of two kinds (device configuration, Settings Catalog policy) and one assignment. The other kinds were tested offline only.
- **Target level**: Partial. **Validated level**: Partial since 2026-12-26.

### 37. Device categories

- **Export**: list. The category of each device is not saved.
- **Restore**: `POST`, `PATCH`. No assignments.
- **Target level**: Full. **Validated level**: Full since 2026-12-25.

### 38. Enrollment restrictions

- **Export**: the device limit and platform restrictions of the enrollment configurations, with their assignments.
- **Restore**: `POST`, `PATCH`, `setPriority` when needed, `assign`. An Intune administrator must sign in: Intune refuses the creation to an application (HTTP 403, "Tenant is not Global Admin or Intune Service Admin", test tenant, 2026-12-25). The platform of a restriction is sent at the creation only: Intune refuses it in an update (HTTP 400). Two restrictions of the same name for two platforms are two objects.
- **Tested on the test tenant** (2026-12-26, administrator sign-in): a device limit and an Android restriction, with creation, update, assignment, rollback and creation again from a real backup. The other platforms were tested offline only.
- **Never written**: the default restrictions (priority 0): a wrong value can stop every enrollment. An assignment with an exclusion is blocked, as for type 24.
- **Target level**: Partial. **Validated level**: Partial since 2026-12-26.

### 39. Other enrollment settings

- Every other enrollment configuration: Windows Hello for Business, Windows restore, co-management, notifications.
- **Export**: with the assignments.
- **Restore**: only the settings made for groups: `POST`, `PATCH`, `assign`. Tested on the test tenant (2026-12-26) with a co-management setting: creation, update, assignment, rollback and creation again from a real backup. Intune creates it with the Default scope tag only: the plan says so. Its scope tags are read in the list: Intune leaves them out of the setting read alone. Windows Hello for Business is blocked: Intune has one setting for the whole tenant and refused another one (HTTP 403, application and administrator). The default settings (priority 0) are never written: they apply to the enrollment of the whole tenant. Notifications are blocked: they name message templates that are other objects. An assignment with an exclusion is blocked, as for type 24.
- **Target level**: Partial. **Validated level**: Partial since 2026-12-26.

### 40. Intune tenant settings and device cleanup rules

- **Export**: `GET /deviceManagement/settings`, one object without id nor name: the tool gives it both (`deviceManagementSettings`, `Intune tenant settings`). `GET /deviceManagement/managedDeviceCleanupRules`.
- **Restore**: the cleanup rules only (`POST`, `PATCH`), tested on the test tenant with one rule (2026-12-26). The settings of the tenant are never written: their address is not in the list of write addresses.
- **Target level**: Partial. **Validated level**: Partial since 2026-12-26.

### 41. Reusable settings

- **What they are**: content that several policies share and name by its id: Linux compliance script (type 13), firewall address group and device control group (type 16), custom profile of visionOS and tvOS (type 4).
- **Export**: list, then `GET /deviceManagement/reusablePolicySettings/{id}?$select=...,settingInstance`. Without its name in `$select`, Graph does not return the content; an object read without it is an error, never an empty backup.
- **Not listed by Intune**: the custom profiles of visionOS and tvOS. The backup reads by its id each one that a saved policy uses. One that no policy uses is not backed up.
- **Restore**: `POST`, before the policies that use it. Update: `PUT` with the whole object (Graph documents `PATCH`; Intune has no such route, HTTP 400). Intune refuses any change of a custom profile of visionOS or tvOS: the target keeps its content, the preview and the report say so, and the validation is `Partial`.
- **Values given by Intune**: the inner id of a firewall address group is new at each creation. It is not a difference, and an update keeps the one of the target. The report lists it under the normalized values.
- **Match**: name and setting definition. In another tenant, a custom profile of visionOS or tvOS is never found by its name, because Intune does not list it: a new one is created. Name the existing one in the mapping file to use it.
- **Tested** on the test tenant on 2026-12-26 (certificate sign-in): Linux script, firewall address group and visionOS profile, each with a policy that uses it: creation from another tenant, change, second run without a write, rollback of each operation, creation again after a deletion. Not tested on a real tenant: device control groups, and a tvOS profile.
- **Assignments, scope tags**: none. A change applies to every policy that uses the setting.
- **Target level**: Full. **Validated level**: Partial since 2026-12-26: Intune refuses to change the custom profiles of visionOS and tvOS, and the kinds above were not all tested.
- **Permissions**: `DeviceManagementConfiguration.Read.All` / `DeviceManagementConfiguration.ReadWrite.All`.

## Permissions summary

| Action | Permissions (delegated or application) |
| --- | --- |
| Backup | `DeviceManagementConfiguration.Read.All`, `DeviceManagementApps.Read.All`, `DeviceManagementServiceConfig.Read.All`, `DeviceManagementScripts.Read.All`, `DeviceManagementRBAC.Read.All`, `DeviceManagementManagedDevices.Read.All`, `Group.Read.All` |
| Restore | The `ReadWrite.All` equivalents of the Intune permissions above, plus `Group.Read.All` (groups are never created) |
| Compare | Same as Backup |

`DeviceManagementServiceConfig` covers enrollment configurations, Autopilot profiles, company portal branding and terms and conditions; `DeviceManagementManagedDevices` covers device categories and device cleanup rules; notification message templates use `DeviceManagementConfiguration` (Microsoft Graph documentation). `Group.Read.All` is used to save group names with assignments and to resolve them in the target. Delegated sign-in also requires an Intune role that allows the operation (for example Intune Administrator, or a custom role).

## Restore order (dependency layers)

1. Scope tags
2. Assignment filters, app categories, device categories, notification message templates, compliance scripts, reusable settings
3. Apps (26), then app relationships
4. Certificate trusted root profiles
5. Other device configuration profiles, Settings Catalog, administrative templates, endpoint security, update profiles, scripts
6. Compliance policies (need templates and compliance scripts)
7. App protection and app configuration policies (need apps)
8. Autopilot profiles, device preparation, Enrollment Status Page (need apps and scripts), terms and conditions

Assignments are written right after each object, because they only reference groups (never created) and objects of earlier layers. App relationships are written after every object exists (deferred step). The final order is computed from the references and the catalog layers (see ARCHITECTURE.md); this list is the expected result.

## Limitations common to several types

- **Restore risk, missing Microsoft template or definition** (types 4, 5, 16): the plan reads each template and each ADMX definition in the target. When one is missing or cannot be read, the object is blocked before any write. An imported ADMX is not validated.
- **Names that differ only by letter case or by spaces at the ends** (objects, references and groups): Intune keeps such names apart. The object or the assignment is blocked until the choice is written in the mapping file. Several candidates are ambiguous and stay blocked.
- **References inside setting values** (types 4, 13, 16): a policy that uses a reusable setting (type 41) gets the id of the target. It is blocked before any write when the target has no such setting and the restore does not create it, or when the backup was made before version 1.0.0.
- **Creation of a deleted object from a real backup**: tested with fictitious objects only; the new object gets a new id.
- **Notify action of a compliance policy** (type 12): restored with its message template on the test tenant; the delivery of the e-mail was not tested.
- **App not published yet** (types 26, 27): Intune can refuse its assignments; restore them again with `AssignmentsOnly` once the app is published.

## Offline restore tests

The restore engine is tested offline against a stateful fake tenant built from the anonymized fixtures. These tests check the engine, not Graph: they do not raise any validated level.

| Scenario | Result expected and checked |
| --- | --- |
| Cross-tenant into an empty tenant with groups of the same names | 27 objects created in validation mode, 11 blocked (imported ADMX, store-synced apps, roles, policy set, other enrollment settings and tenant settings export only, app with content, compliance policy whose group no longer exists, default ESP), 4 skipped (default scope tag, built-in remediation, default portal profile, default restriction); 21 Verified, 5 Partial (3 secrets not exported: OMA-URI, Wi-Fi key, Settings Catalog; legacy intent being migrated; ESP priority shifted by Intune), 0 Failed; no source id sent |
| Same tenant, nothing changed | no write in any mode |
| Same tenant, object deleted / property changed / assignments changed | object recreated / updated with snapshot / assignments merged or replaced; each rolled back |
| Copy with suffix | copies created without assignments, originals unchanged |
| Ambiguous group or object, missing group, mapping file | blocked with reason; `-SkipUnresolvedAssignments`; manual entries checked against the target |
| Interrupted run | resume without creating any object twice; creation started but not confirmed is adopted |

## Not verified on a real tenant

- Settings Catalog: `PUT` on update with the secret settings of the target kept; behaviour of each kind of secret setting; policies with more than one page of settings.
- Legacy intents: `createInstance` with `settingsDelta`, then `updateSettings` on update.
- Include secrets: `getOmaSettingPlainTextValue` with an application sign-in that holds the write permission. With `DeviceManagementConfiguration.Read.All` alone, Graph refuses the value (HTTP 403, test tenant, 2026-12-25). The backup and the restore of a secret OMA-URI value were verified on the test tenant on 2026-12-25 with a delegated sign-in that also held the write permission.
- Certificate profiles: names of the reference properties of each subtype (trusted root, identity certificate).
- Archive size and duration for a large tenant.
