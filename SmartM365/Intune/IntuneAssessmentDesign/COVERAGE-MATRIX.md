# Coverage matrix

Catalog 0.4.0. Endpoints are in the beta version of Microsoft Graph unless noted: several Intune objects are complete only there, and Microsoft can change it without notice. Only read permissions are used. Without a permission, the type is reported as refused and the rules that need it give "Not evaluated".

## Configuration objects

| Id | Type | Endpoint | Permission |
| --- | --- | --- | --- |
| 1 | Scope tags | `/deviceManagement/roleScopeTags` | `DeviceManagementRBAC.Read.All` |
| 2 | Assignment filters | `/deviceManagement/assignmentFilters` | `DeviceManagementConfiguration.Read.All` |
| 3 | Device configuration profiles (templates) | `/deviceManagement/deviceConfigurations` | `DeviceManagementConfiguration.Read.All` |
| 4 | Settings Catalog policies | `/deviceManagement/configurationPolicies`<br>+ `/{id}/settings` | `DeviceManagementConfiguration.Read.All` |
| 5 | Administrative templates | `/deviceManagement/groupPolicyConfigurations`<br>+ `/{id}/definitionValues?$expand=definition($select=id,classType,displayName,categoryPath)` | `DeviceManagementConfiguration.Read.All` |
| 6 | Imported ADMX files | `/deviceManagement/groupPolicyUploadedDefinitionFiles` | `DeviceManagementConfiguration.Read.All` |
| 7 | Windows Update rings | `/deviceManagement/deviceConfigurations` | `DeviceManagementConfiguration.Read.All` |
| 8 | Feature update profiles | `/deviceManagement/windowsFeatureUpdateProfiles` | `DeviceManagementConfiguration.Read.All` |
| 9 | Quality update profiles (expedite) | `/deviceManagement/windowsQualityUpdateProfiles` | `DeviceManagementConfiguration.Read.All` |
| 10 | Quality update policies (hotpatch) | `/deviceManagement/windowsQualityUpdatePolicies` | `DeviceManagementConfiguration.Read.All` |
| 11 | Driver update profiles | `/deviceManagement/windowsDriverUpdateProfiles` | `DeviceManagementConfiguration.Read.All` |
| 12 | Compliance policies | `/deviceManagement/deviceCompliancePolicies` | `DeviceManagementConfiguration.Read.All` |
| 13 | Settings Catalog compliance policies | `/deviceManagement/compliancePolicies`<br>+ `/{id}/settings` | `DeviceManagementConfiguration.Read.All` |
| 14 | Compliance scripts | `/deviceManagement/deviceComplianceScripts` | `DeviceManagementScripts.Read.All` |
| 15 | Notification message templates | `/deviceManagement/notificationMessageTemplates`<br>+ `/{id}/localizedNotificationMessages` | `DeviceManagementConfiguration.Read.All` |
| 16 | Endpoint security policies | `/deviceManagement/configurationPolicies`<br>+ `/{id}/settings` | `DeviceManagementConfiguration.Read.All` |
| 17 | Legacy endpoint security policies and baselines | `/deviceManagement/intents`<br>+ `/{id}/settings` | `DeviceManagementConfiguration.Read.All` |
| 18 | Windows PowerShell scripts | `/deviceManagement/deviceManagementScripts` | `DeviceManagementScripts.Read.All` |
| 19 | macOS shell scripts | `/deviceManagement/deviceShellScripts` | `DeviceManagementScripts.Read.All` |
| 20 | Remediations | `/deviceManagement/deviceHealthScripts` | `DeviceManagementScripts.Read.All` |
| 21 | macOS custom attributes | `/deviceManagement/deviceCustomAttributeShellScripts` | `DeviceManagementScripts.Read.All` |
| 22 | Windows Autopilot deployment profiles | `/deviceManagement/windowsAutopilotDeploymentProfiles` | `DeviceManagementServiceConfig.Read.All` |
| 23 | Autopilot device preparation policies | `/deviceManagement/configurationPolicies`<br>+ `/{id}/settings` | `DeviceManagementConfiguration.Read.All` |
| 24 | Enrollment Status Page | `/deviceManagement/deviceEnrollmentConfigurations` | `DeviceManagementServiceConfig.Read.All` |
| 25 | App categories | `/deviceAppManagement/mobileAppCategories` | `DeviceManagementApps.Read.All` |
| 26 | Apps without content | `/deviceAppManagement/mobileApps`<br>+ `/{id}/relationships` | `DeviceManagementApps.Read.All` |
| 27 | Apps with content (Win32, MSI, MSIX, LOB) | `/deviceAppManagement/mobileApps`<br>+ `/{id}/relationships` | `DeviceManagementApps.Read.All` |
| 28 | Store-synced apps (VPP, managed Google Play) | `/deviceAppManagement/mobileApps` | `DeviceManagementApps.Read.All` |
| 29 | App protection policies | `/deviceAppManagement/iosManagedAppProtections`<br>`/deviceAppManagement/androidManagedAppProtections`<br>`/deviceAppManagement/windowsManagedAppProtections` | `DeviceManagementApps.Read.All` |
| 30 | App configuration policies (managed devices) | `/deviceAppManagement/mobileAppConfigurations` | `DeviceManagementApps.Read.All` |
| 31 | App configuration policies (managed apps) | `/deviceAppManagement/targetedManagedAppConfigurations` | `DeviceManagementApps.Read.All` |
| 32 | Windows Information Protection (deprecated) | `/deviceAppManagement/windowsInformationProtectionPolicies`<br>`/deviceAppManagement/mdmWindowsInformationProtectionPolicies` | `DeviceManagementApps.Read.All` |
| 33 | Intune roles and role assignments | `/deviceManagement/roleDefinitions`<br>+ `/{id}/roleAssignments` | `DeviceManagementRBAC.Read.All` |
| 34 | Company portal branding | `/deviceManagement/intuneBrandingProfiles` | `DeviceManagementServiceConfig.Read.All` |
| 35 | Terms and conditions | `/deviceManagement/termsAndConditions` | `DeviceManagementServiceConfig.Read.All` |
| 36 | Policy sets | `/deviceAppManagement/policySets` | `DeviceManagementConfiguration.Read.All` |
| 37 | Device categories | `/deviceManagement/deviceCategories` | `DeviceManagementManagedDevices.Read.All` |
| 38 | Enrollment restrictions (platform, device limit) | `/deviceManagement/deviceEnrollmentConfigurations` | `DeviceManagementServiceConfig.Read.All` |
| 39 | Other enrollment settings (Windows Hello for Business, others) | `/deviceManagement/deviceEnrollmentConfigurations` | `DeviceManagementServiceConfig.Read.All` |
| 40 | Intune tenant settings and device cleanup rules | `/deviceManagement/settings`<br>`/deviceManagement/managedDeviceCleanupRules` | `DeviceManagementConfiguration.Read.All`, `DeviceManagementManagedDevices.Read.All` |
| 41 | Reusable settings | `/deviceManagement/reusablePolicySettings` | `DeviceManagementConfiguration.Read.All` |

Assignments are read with each object that has them.

## Connectors and tenant state

| Id | Type | Endpoint | Permission |
| --- | --- | --- | --- |
| 42 | Multi Admin Approval policies | `/deviceManagement/operationApprovalPolicies` | `DeviceManagementRBAC.Read.All` |
| 43 | Apple MDM push certificate | `/deviceManagement/applePushNotificationCertificate` | `DeviceManagementServiceConfig.Read.All` |
| 44 | Apple enrollment program tokens | `/deviceManagement/depOnboardingSettings`<br>+ `/{id}/enrollmentProfiles` | `DeviceManagementServiceConfig.Read.All` |
| 45 | Apple VPP tokens | `/deviceAppManagement/vppTokens` | `DeviceManagementApps.Read.All` |
| 46 | Managed Google Play connection | `/deviceManagement/androidManagedStoreAccountEnterpriseSettings` | `DeviceManagementConfiguration.Read.All` |
| 47 | Android Enterprise enrollment profiles | `/deviceManagement/androidDeviceOwnerEnrollmentProfiles` | `DeviceManagementConfiguration.Read.All` |
| 48 | Mobile threat defense and Defender connectors | `/deviceManagement/mobileThreatDefenseConnectors` | `DeviceManagementServiceConfig.Read.All` |
| 49 | Compliance partners | `/deviceManagement/complianceManagementPartners` | `DeviceManagementServiceConfig.Read.All` |
| 50 | Device management partners | `/deviceManagement/deviceManagementPartners` | `DeviceManagementServiceConfig.Read.All` |
| 51 | Certificate connectors | `/deviceManagement/ndesConnectors` | `DeviceManagementConfiguration.Read.All` |
| 52 | Active Directory connectors (hybrid join) | `/deviceManagement/domainJoinConnectors` | `DeviceManagementConfiguration.Read.All` |
| 53 | Microsoft Tunnel configurations | `/deviceManagement/microsoftTunnelConfigurations` | `DeviceManagementConfiguration.Read.All` |
| 54 | Remote Help settings | `/deviceManagement/remoteAssistanceSettings` | `DeviceManagementServiceConfig.Read.All` |
| 55 | Windows Autopilot synchronization | `/deviceManagement/windowsAutopilotSettings` | `DeviceManagementServiceConfig.Read.All` |
| 56 | Licenses | `/subscribedSkus` (v1.0) | `Organization.Read.All` |

## Entra option

Off by default; asked with `-IncludeEntra`, or by the name of a type.

| Id | Type | Endpoint | Permission |
| --- | --- | --- | --- |
| 57 | Conditional Access policies | `/identity/conditionalAccess/policies` (v1.0) | `Policy.Read.All` |
| 58 | Named locations | `/identity/conditionalAccess/namedLocations` (v1.0) | `Policy.Read.All` |
| 59 | Automatic enrollment scope | `/policies/mobileDeviceManagementPolicies`, `/policies/mobileAppManagementPolicies` | `Policy.Read.All`, delegated only |

Also read: `/organization` (name), `/groups/{id}` (name and membership rule of the groups used), `/deviceManagement/managedDeviceOverview` (number of devices for each platform).

## Limits

- **Setting names**: the Settings Catalog gives names in English only. Names of the older templates come from a table of this tool, in English and French. A name built from the technical name is marked `*`, and the documents give the share of such names.
- **Imported ADMX files**: their content is never returned by Graph.
- **Autopilot device preparation**: the device group is not readable with GET.
- **Enrollment status page and enrollment restrictions**: Intune can record an excluded group as an included one. Check these assignments in the admin center.
- **LAPS switch in Entra**: to check by hand. **MDM and MAM user scope**: by hand too, except with the Entra option and a delegated sign-in.
- **Conflicts**: certain only when two objects have a common target. Group members are not read.
- **Apps**: packages are not read. Microsoft built-in apps are left out.

## Never stored

- Script contents, profile files and certificates: only size, SHA-256 and signs of secrets.
- Secret values, tokens, QR codes, values of OMA-URI settings and of app configurations.
- Devices, users and group members. The accounts named in a Conditional Access policy are only counted.
