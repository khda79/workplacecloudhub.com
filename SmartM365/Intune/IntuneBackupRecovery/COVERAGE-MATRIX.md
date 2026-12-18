# Smart Intune Backup & Recovery - Coverage Matrix

Status: L1-B delivered offline; live read validation (L1-C) pending. Catalog version: 0.1.0 (draft). Last update: 2026-12-18.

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

Each type has a **target level** (what the design aims for) and a **validated level** (what tests proved). Until a type is validated, the tool treats it as **ExportOnly** for restore, whatever its target level. The validated level only changes after a recorded restore test on a test tenant (L3 same tenant, L4 cross-tenant).

## Verification status of this matrix

All endpoints and behaviours below come from the Microsoft Graph documentation and known Intune behaviour. None of them has been verified live yet. L1-B is developed and tested offline with anonymized fixtures; column **Verified** is updated during the separate live read validation (read-only export on a test tenant, minimal read permissions) and L3/L4 (restore tests). No type is declared Full without a real backup and restore test.

| Value | Meaning |
| --- | --- |
| Doc | From documentation, not yet verified |
| Read | Export verified live |
| Same | Same-tenant restore verified |
| Cross | Cross-tenant restore verified |

## Summary

API: `beta` means the type or a required part of it is only available in Graph beta. The tool uses beta for every Intune type to get complete objects; v1.0 is not enough for most of them.

| # | Domain | Type | Endpoint (under `https://graph.microsoft.com/beta`) | Adapter | Target | Validated | Verified |
| --- | --- | --- | --- | --- | --- | --- | --- |
| 1 | Shared | Scope tags | `/deviceManagement/roleScopeTags` | Generic | Full | - | Doc |
| 2 | Shared | Assignment filters | `/deviceManagement/assignmentFilters` | Generic | Full | - | Doc |
| 3 | Configuration | Device configuration profiles (templates) | `/deviceManagement/deviceConfigurations` | DeviceConfiguration | Partial | - | Doc |
| 4 | Configuration | Settings Catalog policies | `/deviceManagement/configurationPolicies` | SettingsCatalog | Full | - | Doc |
| 5 | Configuration | Administrative templates (ADMX) | `/deviceManagement/groupPolicyConfigurations` | AdminTemplates | Full | - | Doc |
| 6 | Configuration | Imported ADMX files | `/deviceManagement/groupPolicyUploadedDefinitionFiles` | Generic | ExportOnly | - | Doc |
| 7 | Updates | Windows Update rings | `/deviceManagement/deviceConfigurations` (type `windowsUpdateForBusinessConfiguration`) | DeviceConfiguration | Full | - | Doc |
| 8 | Updates | Feature update profiles | `/deviceManagement/windowsFeatureUpdateProfiles` | Generic | Full | - | Doc |
| 9 | Updates | Quality update profiles (expedite) | `/deviceManagement/windowsQualityUpdateProfiles` | Generic | Full | - | Doc |
| 10 | Updates | Quality update policies (hotpatch) | `/deviceManagement/windowsQualityUpdatePolicies` | Generic | Full | - | Doc |
| 11 | Updates | Driver update profiles | `/deviceManagement/windowsDriverUpdateProfiles` | Generic | Partial | - | Doc |
| 12 | Compliance | Compliance policies | `/deviceManagement/deviceCompliancePolicies` | Compliance | Full | - | Doc |
| 13 | Compliance | Settings Catalog compliance (Linux, newer platforms) | `/deviceManagement/compliancePolicies` | SettingsCatalog | Full | - | Doc |
| 14 | Compliance | Compliance scripts | `/deviceManagement/deviceComplianceScripts` | Scripts | Full | - | Doc |
| 15 | Compliance | Notification message templates | `/deviceManagement/notificationMessageTemplates` | Generic + children | Full | - | Doc |
| 16 | Endpoint security | Settings Catalog based (templateReference) | `/deviceManagement/configurationPolicies` | SettingsCatalog | Full / Partial (EDR) | - | Doc |
| 17 | Endpoint security | Legacy intents and baselines | `/deviceManagement/intents` | EndpointSecurityIntents | Partial | - | Doc |
| 18 | Scripts | Windows PowerShell scripts | `/deviceManagement/deviceManagementScripts` | Scripts | Full | - | Doc |
| 19 | Scripts | macOS shell scripts | `/deviceManagement/deviceShellScripts` | Scripts | Full | - | Doc |
| 20 | Scripts | Remediations | `/deviceManagement/deviceHealthScripts` | Scripts | Full | - | Doc |
| 21 | Scripts | macOS custom attributes | `/deviceManagement/deviceCustomAttributeShellScripts` | Scripts | Full | - | Doc |
| 22 | Enrollment | Windows Autopilot deployment profiles | `/deviceManagement/windowsAutopilotDeploymentProfiles` | Autopilot | Full | - | Doc |
| 23 | Enrollment | Autopilot device preparation policies | `/deviceManagement/configurationPolicies` (template family `enrollmentConfiguration`) | SettingsCatalog | Partial | - | Doc |
| 24 | Enrollment | Enrollment Status Page | `/deviceManagement/deviceEnrollmentConfigurations` (type `windows10EnrollmentCompletionPageConfiguration`) | EnrollmentConfiguration | Partial | - | Doc |
| 25 | Apps | App categories | `/deviceAppManagement/mobileAppCategories` | Generic | Full | - | Doc |
| 26 | Apps | Apps without content (Store new, web, Microsoft 365 Apps, Edge, store links) | `/deviceAppManagement/mobileApps` | Apps | Full | - | Doc |
| 27 | Apps | Apps with content (Win32, MSI, MSIX, LOB iOS/Android/macOS) | `/deviceAppManagement/mobileApps` | Apps | ExportOnly | - | Doc |
| 28 | Apps | Apps synced from a store account (VPP, managed Google Play) | `/deviceAppManagement/mobileApps` | Apps | ExportOnly | - | Doc |
| 29 | Apps | App protection policies (iOS, Android, Windows MAM) | `/deviceAppManagement/iosManagedAppProtections`, `androidManagedAppProtections`, `windowsManagedAppProtections` | AppProtection | Full | - | Doc |
| 30 | Apps | App configuration, managed devices | `/deviceAppManagement/mobileAppConfigurations` | AppConfiguration | Partial | - | Doc |
| 31 | Apps | App configuration, managed apps | `/deviceAppManagement/targetedManagedAppConfigurations` | AppProtection | Full | - | Doc |
| 32 | Apps | Windows Information Protection (deprecated) | `/deviceAppManagement/windowsInformationProtectionPolicies`, `mdmWindowsInformationProtectionPolicies` | Generic | ExportOnly | - | Doc |

### Not in v1

| Type | Planned | Reason |
| --- | --- | --- |
| RBAC roles and role assignments | v2 | Restore changes administrative access; needs its own safety design. |
| Intune branding (company portal) | v2 | Low risk, low priority. |
| Terms and conditions | v2 | |
| Policy sets | v2 | Pure references to other objects; needs all referenced types validated first. |
| Device categories | v2 | |
| Enrollment restrictions (platform, limit), Windows Hello for Business enrollment settings | v2 | Same endpoint as ESP, different safety rules (default objects). |
| Apple ADE profiles, VPP tokens, APNs certificate, Android Enterprise binding | NotSupported | Tenant-bound tokens and certificates; must be configured manually in each tenant. |
| Connectors (Defender for Endpoint, NDES, Jamf, partner compliance, Mobile Threat Defense) | NotSupported | External services; documented as external dependency of the objects that use them. |
| Autopilot device identities (hardware hashes) | NotSupported | Device inventory, not configuration. |
| Tenant-wide Intune settings (compliance validity period, device cleanup rules) | v2 | |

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
- **Beta only**: yes.
- **Permissions**: `DeviceManagementConfiguration.Read.All` / `DeviceManagementConfiguration.ReadWrite.All`.

### 3. Device configuration profiles (template based)

Covers all `deviceConfiguration` subtypes: device restrictions, custom OMA-URI, Wi-Fi, VPN, email, certificates (trusted root, SCEP, PKCS, imported PKCS), kiosk, Defender legacy, iOS/macOS custom profiles (`.mobileconfig`), Android Enterprise profiles, etc.

- **Export**: list, then `GET /deviceConfigurations/{id}?$expand=assignments`. Encrypted OMA-URI values are not exported: they are recorded as missing secrets. From L5 only, the opt-in **Include secrets** option (off by default, encrypted backup required) reads them with `GET /deviceConfigurations/{id}/getOmaSettingPlainTextValue(secretReferenceValueId='...')` (beta), when Graph returns them.
- **Restore**: `POST /deviceConfigurations` with the full `@odata.type`. Match key: `displayName` + `@odata.type`. Certificate profiles that reference a trusted root use a navigation reference (`rootCertificate@odata.bind` or equivalent for each subtype), set after the trusted root profile is created.
- **Assignments**: `POST /deviceConfigurations/{id}/assign`.
- **References to remap**: trusted root certificate profile (SCEP, PKCS, Wi-Fi/VPN EAP server validation), identity certificate profile (Wi-Fi, VPN), `roleScopeTagIds`, app IDs in some kiosk and Android Enterprise profiles.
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
- **References to remap**: `roleScopeTagIds`; setting values that hold object IDs (rare: some certificate and app references); `templateReference.templateId` must exist in the target.
- **Not exported**: secret settings (`deviceManagementConfigurationSecretSettingValue`) are returned with `valueState = encryptedValueToken` or `notEncrypted` without value depending on the setting.
- **Not restorable**: settings whose definition no longer exists in the target catalog (removed or renamed by Microsoft). Detected before restore by checking `settingDefinitionId` against `/configurationSettings` in the target.
- **Manual intervention**: re-enter secret settings.
- **Target level**: Full (Partial for policies that contain secret settings).
- **Permissions**: `DeviceManagementConfiguration.Read.All` / `DeviceManagementConfiguration.ReadWrite.All`.

### 5. Administrative templates (ADMX)

- **Export**: list, then `GET /groupPolicyConfigurations/{id}/definitionValues?$expand=definition($select=id,classType,displayName,categoryPath),presentationValues($expand=presentation)`.
- **Restore**: `POST /groupPolicyConfigurations` (name, description, scope tags), then `POST /groupPolicyConfigurations/{id}/updateDefinitionValues` with `added` items that bind `definition@odata.bind` and `presentation@odata.bind`.
- **Assignments**: `POST /groupPolicyConfigurations/{id}/assign`.
- **References to remap**: `groupPolicyDefinition` and `groupPolicyPresentation` IDs. Built-in definitions have the same IDs in every tenant; definitions from imported ADMX files (type 6) have tenant-specific IDs and are remapped by `categoryPath` + `displayName` + `classType`.
- **External dependencies**: imported ADMX files must exist in the target for policies that use them.
- **Target level**: Full for built-in ADMX, Partial when imported ADMX are used.
- **Permissions**: `DeviceManagementConfiguration.Read.All` / `DeviceManagementConfiguration.ReadWrite.All`.

### 6. Imported ADMX files

- **Export**: `GET /groupPolicyUploadedDefinitionFiles?$expand=groupPolicyOperations`, file content and language files.
- **Restore**: not in v1 (upload is asynchronous and order-sensitive with dependent ADMX). Backup keeps the files so the administrator can import them manually.
- **Target level**: ExportOnly (v2 candidate for Full).

### 7. Windows Update rings

- Same endpoint and behaviour as type 3, subtype `windowsUpdateForBusinessConfiguration`. Shown as its own category in the GUI.
- **Not restorable**: ring state actions (pause, uninstall, extend) are device-time actions, not configuration.
- **Target level**: Full.

### 8. Feature update profiles

- **Export**: `GET /windowsFeatureUpdateProfiles/{id}?$expand=assignments`.
- **Restore**: `POST /windowsFeatureUpdateProfiles`. `featureUpdateVersion` must still be offered by Microsoft; an expired version is reported as Failed.
- **Assignments**: `POST /windowsFeatureUpdateProfiles/{id}/assign`.
- **External dependencies**: Windows Autopatch / WUfB deployment service licensing and the data processor setting in the target tenant.
- **Beta only**: yes.
- **Target level**: Full.

### 9. Quality update profiles (expedite)

- Same pattern as type 8 on `/windowsQualityUpdateProfiles`. The expedited release (`expeditedUpdateSettings.qualityUpdateRelease`) must still be available.
- **Beta only**: yes. **Target level**: Full.

### 10. Quality update policies (hotpatch)

- Same pattern on `/windowsQualityUpdatePolicies`.
- **Beta only**: yes. **Target level**: Full. Endpoint is recent: verified first during the live read validation.

### 11. Driver update profiles

- **Export**: `GET /windowsDriverUpdateProfiles/{id}?$expand=assignments`, plus `driverInventories` for documentation.
- **Restore**: profile only (`approvalType`, `deploymentDeferralInDays`).
- **Not restorable**: driver approvals and inventories depend on the devices of the source tenant.
- **Manual intervention**: approve drivers again in the target when the profile uses manual approval.
- **Beta only**: yes. **Target level**: Partial.

### 12. Compliance policies

- **Export**: `GET /deviceCompliancePolicies/{id}?$expand=scheduledActionsForRule($expand=scheduledActionConfigurations),assignments`.
- **Restore**: `POST /deviceCompliancePolicies` with `scheduledActionsForRule` in the body (the block action is mandatory at creation). Update: PATCH of the policy, then `POST /deviceCompliancePolicies/{id}/scheduleActionsForRules` for actions.
- **Assignments**: `POST /deviceCompliancePolicies/{id}/assign`.
- **References to remap**: `notificationTemplateId` in scheduled action configurations (type 15), `notificationMessageCCList` (group IDs), `deviceCompliancePolicyScript.deviceComplianceScriptId` (type 14), `roleScopeTagIds`.
- **External dependencies**: Mobile Threat Defense connector when the policy requires a threat level.
- **Target level**: Full.
- **Permissions**: `DeviceManagementConfiguration.Read.All` / `DeviceManagementConfiguration.ReadWrite.All`.

### 13. Settings Catalog compliance

- Same behaviour as type 4 on `/compliancePolicies`, with `scheduledActionDefinitions` expanded and restored.
- **Beta only**: yes. **Target level**: Full.

### 14. Compliance scripts

- **Export**: list, then `GET /deviceComplianceScripts/{id}` (`detectionScriptContent` is only returned per item).
- **Restore**: `POST /deviceComplianceScripts`.
- **Assignments**: none (used through compliance policies).
- **Target level**: Full.

### 15. Notification message templates

- **Export**: `GET /notificationMessageTemplates/{id}?$expand=localizedNotificationMessages`.
- **Restore**: `POST /notificationMessageTemplates`, then one `POST .../localizedNotificationMessages` per language.
- **Not restorable**: `brandingOptions` that depend on the target company portal branding render with the target branding.
- **Target level**: Full.

### 16. Endpoint security, Settings Catalog based

Antivirus, firewall, firewall rules, disk encryption, attack surface reduction, account protection, EDR, LAPS, app control for business and newer security baselines all use `/configurationPolicies` with a `templateReference`.

- Same export and restore as type 4. `templateReference.templateId` must exist in the target (checked before restore against `/configurationPolicyTemplates`).
- **External dependencies**: EDR onboarding uses the Defender for Endpoint connector of the target tenant (`auto from connector`); a policy that embeds an onboarding blob from the source tenant must not be restored as-is: the adapter flags it and switches to connector mode only if the administrator confirms.
- **Target level**: Full; EDR onboarding Partial.

### 17. Endpoint security legacy intents and baselines

- **Export**: `GET /intents/{id}?$expand=settings,categories,assignments` and the template id/version (`templateId`).
- **Restore**: `POST /templates/{templateId}/createInstance` with `settingsDelta`. If the template version is deprecated or missing in the target, restore fails before any write and proposes ExportOnly.
- **Assignments**: `POST /intents/{id}/assign`.
- **Not restorable**: intents whose template has been retired by Microsoft (migration to Settings Catalog templates). Graph may still allow reading them in the source.
- **Target level**: Partial.

### 18. Windows PowerShell scripts

- **Export**: list, then `GET /deviceManagementScripts/{id}` (`scriptContent` base64 only per item), stored also as a `.ps1` file.
- **Restore**: `POST /deviceManagementScripts` with `scriptContent`, `runAsAccount`, `enforceSignatureCheck`, `runAs32Bit`.
- **Assignments**: `POST /deviceManagementScripts/{id}/assign` with `deviceManagementScriptAssignments`.
- **Functional limitation**: a script signed with a certificate trusted only in the source tenant fails on devices when `enforceSignatureCheck` is true. Reported as a warning.
- **Permissions**: `DeviceManagementScripts.Read.All` / `DeviceManagementScripts.ReadWrite.All` (accept `DeviceManagementConfiguration.*` when the tenant consented to it).
- **Target level**: Full.

### 19. macOS shell scripts

- Same pattern as type 18 on `/deviceShellScripts` (`.sh` file kept). **Target level**: Full.

### 20. Remediations

- **Export**: `GET /deviceHealthScripts/{id}` for `detectionScriptContent` and `remediationScriptContent`, plus `assignments` (they hold `runSchedule`).
- **Restore**: `POST /deviceHealthScripts`; assignments through `POST /deviceHealthScripts/{id}/assign` with `deviceHealthScriptAssignments` and their `runSchedule`.
- **Not restorable**: Microsoft-published scripts (`isGlobalScript = true`): ExportOnly.
- **External dependencies**: target tenant licensing that allows remediations.
- **Target level**: Full.

### 21. macOS custom attributes

- Same pattern as type 18 on `/deviceCustomAttributeShellScripts` (`customAttributeName`, `customAttributeType`). **Target level**: Full.

### 22. Windows Autopilot deployment profiles

- **Export**: `GET /windowsAutopilotDeploymentProfiles/{id}?$expand=assignments`.
- **Restore**: `POST /windowsAutopilotDeploymentProfiles`. Assignments: one `POST /windowsAutopilotDeploymentProfiles/{id}/assignments` per target (no bulk `assign` action).
- **Functional limitation**: `deviceNameTemplate`, `language` and hybrid join settings are restored as-is; hybrid join also needs an Intune Connector for Active Directory and a Domain Join profile (type 3) in the target.
- **Target level**: Full.

### 23. Autopilot device preparation policies

- Settings Catalog policy (type 4 behaviour).
- **References to remap**: the device security group used for enrollment time grouping, which must be owned by the Intune Provisioning Client service principal in the target; allowed apps and scripts referenced by ID.
- **Manual intervention**: create or check the device group and its owner in the target.
- **Target level**: Partial.

### 24. Enrollment Status Page

- **Export**: `GET /deviceEnrollmentConfigurations?$filter=...` limited to `windows10EnrollmentCompletionPageConfiguration`, with `assignments`.
- **Restore**: `POST /deviceEnrollmentConfigurations`, then `POST /deviceEnrollmentConfigurations/{id}/setPriority`. Assignments: `POST /deviceEnrollmentConfigurations/{id}/assign` with `enrollmentConfigurationAssignments`.
- **References to remap**: `selectedMobileAppIds` (blocking apps, type 26/27), `roleScopeTagIds`.
- **Not restorable**: the default ESP (priority 0) is never created: only updated, and only in modes that allow updates.
- **Target level**: Partial (depends on the apps being restored first).

### 25. App categories

- **Export**: `GET /mobileAppCategories`. **Restore**: `POST /mobileAppCategories` for non built-in categories. Match key: `displayName`. **Target level**: Full.

### 26. Apps without content

`winGetApp` (Microsoft Store new), `webApp`, `windowsWebApp`, `officeSuiteApp` (Microsoft 365 Apps), `windowsMicrosoftEdgeApp`, `macOSMicrosoftEdgeApp`, store links (`iosStoreApp`, `androidStoreApp`), built-in app references.

- **Export**: list with `$filter` excluding store-synced types, then `GET /mobileApps/{id}?$expand=categories,assignments` (gets `largeIcon`), plus `/relationships` (dependencies and supersedence).
- **Restore**: `POST /mobileApps` with the full `@odata.type`; categories through `$ref`; relationships after all apps exist (`POST /mobileApps/{id}/updateRelationships`).
- **Assignments**: `POST /mobileApps/{id}/assign` (intent, settings, filters).
- **References to remap**: categories, dependency and supersedence app IDs, `roleScopeTagIds`.
- **Not restorable**: `winGetApp` creation is asynchronous (publishing state); the adapter waits for `publishingState = published` before assignment.
- **Permissions**: `DeviceManagementApps.Read.All` / `DeviceManagementApps.ReadWrite.All`.
- **Target level**: Full.

### 27. Apps with content

`win32LobApp`, `windowsMobileMSI`, `windowsUniversalAppX`, `macOSLobApp`, `macOSPkgApp`, `macOSDmgApp`, `iosLobApp`, `androidLobApp`, `managedAndroidLobApp`, `managedIOSLobApp`.

- **Export**: as type 26, plus detection and requirement rules (including script content), return codes and MSI information. The binary content (`.intunewin`, `.msi`, `.ipa`, `.apk`, ...) **cannot be downloaded** through Graph.
- **Restore**: not in v1. The tool never creates an app without its content and never assigns an incomplete app. The backup keeps metadata, rules, relationships and assignments so the app can be rebuilt.
- **Manual intervention**: rebuild the package (for example with Smart IntunePackager), then use **Restore Assignments Only** to apply the saved assignments to the new app.
- **Future**: restore with a package supplied by the operator, through a validated Smart IntunePackager integration.
- **Target level**: ExportOnly.

### 28. Store-synced apps

`iosVppApp`, `macOsVppApp`, `androidManagedStoreApp`, `androidManagedStoreWebApp`, Microsoft Store for Business legacy apps.

- **Export**: metadata and assignments.
- **Restore**: not possible: these apps are created by the sync of a store account bound to the tenant.
- **Manual intervention**: approve or purchase the apps in the target store account, then use **Restore Assignments Only** to apply the saved assignments to the synced apps (matched by bundle ID / package ID).
- **Target level**: ExportOnly for the app; assignments restorable through Assignments Only once the app exists.

### 29. App protection policies

- **Export**: per platform `GET /{platform}ManagedAppProtections/{id}?$expand=apps,assignments`.
- **Restore**: `POST /{platform}ManagedAppProtections`, then `POST .../{id}/targetApps` with the protected apps (public apps are identified by bundle/package ID, same in every tenant).
- **Assignments**: `POST .../{id}/assign` (user groups).
- **Not exported**: deployment summary and per-user status.
- **Target level**: Full.

### 30. App configuration, managed devices

- **Export**: `GET /mobileAppConfigurations/{id}?$expand=assignments`, including `payloadJson` (Android) or `settings` / `encodedSettingXml` (iOS).
- **Restore**: `POST /mobileAppConfigurations`.
- **References to remap**: `targetedMobileApps` (app IDs: the target app must exist; store-synced apps must be synced first), `roleScopeTagIds`.
- **Not exported**: some Android Enterprise permission and connected-apps settings tied to the managed Google Play account.
- **Target level**: Partial.

### 31. App configuration, managed apps

- **Export**: `GET /targetedManagedAppConfigurations/{id}?$expand=apps,assignments`.
- **Restore**: `POST /targetedManagedAppConfigurations`, then `POST .../{id}/targetApps`.
- **Target level**: Full.

### 32. Windows Information Protection

- Retired by Microsoft. Export kept for documentation. **Target level**: ExportOnly.

## Permissions summary

| Action | Permissions (delegated or application) |
| --- | --- |
| Backup | `DeviceManagementConfiguration.Read.All`, `DeviceManagementApps.Read.All`, `DeviceManagementServiceConfig.Read.All`, `DeviceManagementScripts.Read.All`, `DeviceManagementRBAC.Read.All`, `Group.Read.All` |
| Restore | The `ReadWrite.All` equivalents of the Intune permissions above, plus `Group.Read.All` (groups are never created) |
| Compare | Same as Backup |

`DeviceManagementServiceConfig` covers enrollment configurations and Autopilot profiles. `Group.Read.All` is used to save group names with assignments and to resolve them in the target. Delegated sign-in also requires an Intune role that allows the operation (for example Intune Administrator, or a custom role).

## Restore order (dependency layers)

1. Scope tags
2. Assignment filters, app categories, notification message templates, compliance scripts
3. Apps (26), then app relationships
4. Certificate trusted root profiles
5. Other device configuration profiles, Settings Catalog, administrative templates, endpoint security, update profiles, scripts
6. Compliance policies (need templates and compliance scripts)
7. App protection and app configuration policies (need apps)
8. Autopilot profiles, device preparation, Enrollment Status Page (need apps and scripts)
9. Assignments of every restored object, last

The final order is computed by the dependency graph (see ARCHITECTURE.md); this list is the expected result.

## Open points to verify during the live read validation

- Exact secret behaviour of Settings Catalog secret settings per setting type.
- `getOmaSettingPlainTextValue` availability with application permissions.
- `windowsQualityUpdatePolicies` (hotpatch) schema and permissions.
- Reference property names of each certificate profile subtype (trusted root, identity certificate).
- Page size and pagination of `/configurationPolicies/{id}/settings` on large policies.
- Behaviour of `winGetApp` creation in a tenant where the Store app is not yet available.
