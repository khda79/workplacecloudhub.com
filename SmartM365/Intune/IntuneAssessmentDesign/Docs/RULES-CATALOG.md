# Rules catalog

Rules version 1.2.0: 70 rules. The texts are written for this tool; each rule links to its Microsoft page.
Origin `Field`: advice of the authors, with its own score. `*`: the threshold is chosen by the authors, not by Microsoft.

## App protection and configuration

| Rule | Title | Severity | Origin | Page | Page updated | Checked on |
| --- | --- | --- | --- | --- | --- | --- |
| IAD-MAM-001 1.0.0 | An app protection policy is assigned on iOS/iPadOS | High | Microsoft | [ref-zero-trust-data](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-data) | 2026-07-01 | 2026-12-26 |
| IAD-MAM-002 1.0.0 | An app protection policy is assigned on Android | High | Microsoft | [ref-zero-trust-data](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-data) | 2026-07-01 | 2026-12-26 |
| IAD-MAM-003 1.0.0 | App protection requires a PIN | Medium | Microsoft | [data-protection-framework](https://learn.microsoft.com/en-us/intune/app-management/protection/data-protection-framework) | 2026-11-30 | 2026-12-26 |
| IAD-MAM-004 1.0.0 | App protection reaches level 2 for data transfer | Medium | Microsoft | [data-protection-framework](https://learn.microsoft.com/en-us/intune/app-management/protection/data-protection-framework) | 2026-11-30 | 2026-12-26 |
| IAD-MAM-005 1.0.0 | Windows Information Protection is no longer used | Medium | Microsoft | [protect-enterprise-data-using-wip](https://learn.microsoft.com/en-us/previous-versions/windows/it-pro/windows-10/security/information-protection/windows-information-protection/protect-enterprise-data-using-wip) | 2026-12-23 | 2026-12-26 |

## Apps

| Rule | Title | Severity | Origin | Page | Page updated | Checked on |
| --- | --- | --- | --- | --- | --- | --- |
| IAD-APP-001 1.0.0 | Autopilot does not mix line-of-business and Win32 applications | Medium | Microsoft | [troubleshooting-faq](https://learn.microsoft.com/en-us/autopilot/troubleshooting-faq) | 2026-11-12 | 2026-12-26 |

## Architecture and connectors

| Rule | Title | Severity | Origin | Page | Page updated | Checked on |
| --- | --- | --- | --- | --- | --- | --- |
| IAD-ARC-001 1.0.0 | The Company Portal shows how to reach the support | Low | Microsoft | [ref-zero-trust-tenant](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-tenant) | 2026-07-01 | 2026-12-26 |
| IAD-ARC-002 1.0.0 | A device cleanup rule is configured | Low | Microsoft | [ref-zero-trust-tenant](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-tenant) | 2026-07-01 | 2026-12-26 |
| IAD-ARC-003 1.0.0 | Endpoint analytics receives data from Windows devices | Low | Microsoft | [ref-zero-trust-tenant](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-tenant) | 2026-07-01 | 2026-12-26 |
| IAD-CON-001 1.0.0 | The Apple MDM push certificate is valid * | Critical | Microsoft | [create-mdm-push-certificate](https://learn.microsoft.com/en-us/intune/device-enrollment/apple/create-mdm-push-certificate) | 2026-11-13 | 2026-12-26 |
| IAD-CON-002 1.0.0 | The Apple enrollment program tokens are valid * | High | Microsoft | [renew-ios-certificate-token](https://learn.microsoft.com/en-us/intune-education/renew-ios-certificate-token) | 2026-06-12 | 2026-12-26 |
| IAD-CON-003 1.0.0 | The Apple location tokens (VPP) are valid * | High | Microsoft | [manage-vpp-apple](https://learn.microsoft.com/en-us/intune/app-management/deployment/manage-vpp-apple) | 2026-12-01 | 2026-12-26 |
| IAD-CON-004 1.0.0 | The synchronization with managed Google Play works | Medium | Microsoft | [connect-managed-google-play](https://learn.microsoft.com/en-us/intune/device-enrollment/android/connect-managed-google-play) | 2026-11-16 | 2026-12-26 |
| IAD-CON-005 1.0.0 | The threat defense connectors respond | High | Microsoft | [enable-connector](https://learn.microsoft.com/en-us/intune/device-security/mobile-threat-defense/enable-connector) | 2026-10-06 | 2026-12-26 |
| IAD-CON-006 1.0.0 | Android devices are connected to Microsoft Defender for Endpoint | Medium | Microsoft | [ref-zero-trust-tenant](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-tenant) | 2026-07-01 | 2026-12-26 |
| IAD-CON-007 1.0.0 | The certificate connectors are active | High | Microsoft | [overview](https://learn.microsoft.com/en-us/intune/fundamentals/certificates/connector/overview) | 2026-10-26 | 2026-12-26 |
| IAD-CON-008 1.0.0 | The Active Directory connectors are active | High | Microsoft | [windows-autopilot-hybrid](https://learn.microsoft.com/en-us/autopilot/windows-autopilot-hybrid) | 2026-11-12 | 2026-12-26 |

## Compliance

| Rule | Title | Severity | Origin | Page | Page updated | Checked on |
| --- | --- | --- | --- | --- | --- | --- |
| IAD-CMP-001 1.1.0 | Devices without a compliance policy are marked not compliant | Critical | Microsoft | [overview](https://learn.microsoft.com/en-us/intune/device-security/compliance/overview) | 2026-12-16 | 2026-12-26 |
| IAD-CMP-002 1.0.0 | A compliance policy is assigned for each managed platform | High | Microsoft | [ref-zero-trust-tenant](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-tenant) | 2026-07-01 | 2026-12-26 |
| IAD-CMP-003 1.0.0 | Windows compliance requires the firewall, antivirus and antispyware | Medium | Microsoft | [zero-trust-identity-device-access-policies-common](https://learn.microsoft.com/en-us/security/zero-trust/zero-trust-identity-device-access-policies-common) | 2026-05-31 | 2026-12-26 |
| IAD-CMP-004 1.0.0 | Windows compliance requires BitLocker, Secure Boot and code integrity | Medium | Microsoft | [zero-trust-identity-device-access-policies-common](https://learn.microsoft.com/en-us/security/zero-trust/zero-trust-identity-device-access-policies-common) | 2026-05-31 | 2026-12-26 |
| IAD-CMP-005 1.0.0 | Windows compliance uses the risk score of Microsoft Defender for Endpoint | Medium | Microsoft | [zero-trust-identity-device-access-policies-common](https://learn.microsoft.com/en-us/security/zero-trust/zero-trust-identity-device-access-policies-common) | 2026-05-31 | 2026-12-26 |
| IAD-CMP-006 1.0.0 | iOS/iPadOS compliance blocks jailbroken devices | High | Microsoft | [ios-ipados-compliance](https://learn.microsoft.com/en-us/intune/device-security/security-configurations/ios-ipados-compliance) | 2026-10-22 | 2026-12-26 |
| IAD-CMP-007 1.0.0 | Android compliance requires the Play Integrity check | High | Microsoft | [android-fully-managed](https://learn.microsoft.com/en-us/intune/device-security/security-configurations/android-fully-managed) | 2026-07-01 | 2026-12-26 |
| IAD-CMP-008 1.0.0 | Each compliance policy sets a minimum OS version | Medium | Microsoft | [manage-devices-with-intune-compliance-policies](https://learn.microsoft.com/en-us/security/zero-trust/manage-devices-with-intune-compliance-policies) | 2026-04-08 | 2026-12-26 |
| IAD-CMP-009 1.0.0 | macOS compliance requires encryption | Medium | Microsoft | [ref-zero-trust-tenant](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-tenant) | 2026-07-01 | 2026-12-26 |

## Conditional Access

| Rule | Title | Severity | Origin | Page | Page updated | Checked on |
| --- | --- | --- | --- | --- | --- | --- |
| IAD-CA-001 1.0.0 | Conditional Access blocks noncompliant devices | High | Microsoft | [ref-zero-trust-data](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-data) | 2026-07-01 | 2026-12-26 |
| IAD-CA-002 1.0.0 | Conditional Access blocks unprotected apps on iOS and Android | High | Microsoft | [ref-zero-trust-data](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-data) | 2026-07-01 | 2026-12-26 |

## Device configuration

| Rule | Title | Severity | Origin | Page | Page updated | Checked on |
| --- | --- | --- | --- | --- | --- | --- |
| IAD-CFG-001 1.0.0 | The Wi-Fi profiles use enterprise authentication | Medium | Microsoft | [ref-zero-trust-data](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-data) | 2026-07-01 | 2026-12-26 |
| IAD-CFG-002 1.0.0 | Platform SSO is configured on macOS | Medium | Microsoft | [ref-zero-trust-tenant](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-tenant) | 2026-07-01 | 2026-12-26 |

## Endpoint security

| Rule | Title | Severity | Origin | Page | Page updated | Checked on |
| --- | --- | --- | --- | --- | --- | --- |
| IAD-SEC-001 1.0.0 | BitLocker is required and assigned on Windows | High | Microsoft | [encrypt-bitlocker-windows](https://learn.microsoft.com/en-us/intune/device-configuration/endpoint-security/encrypt-bitlocker-windows) | 2026-11-11 | 2026-12-26 |
| IAD-SEC-002 1.0.0 | Windows LAPS manages the local administrator password | High | Microsoft | [overview](https://learn.microsoft.com/en-us/intune/device-security/laps/overview) | 2026-11-20 | 2026-12-26 |
| IAD-SEC-003 1.0.0 | The standard protection ASR rules are in Block mode | High | Microsoft | [attack-surface-reduction-rules-overview](https://learn.microsoft.com/en-us/defender-endpoint/attack-surface-reduction-rules-overview) | 2026-12-14 | 2026-12-26 |
| IAD-SEC-004 1.0.0 | Microsoft Defender Antivirus real-time protection is enforced on Windows | High | Microsoft | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-SEC-005 1.0.0 | Windows Firewall is on for the three network profiles | High | Microsoft | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-SEC-006 1.0.0 | FileVault is required on macOS | High | Microsoft | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-SEC-007 1.0.0 | Windows Hello for Business is configured | Medium | Microsoft | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-SEC-008 1.0.0 | A security baseline is assigned on Windows | Medium | Microsoft | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-SEC-009 1.0.0 | Tamper protection is on | High | Microsoft | [tamper-protection-overview](https://learn.microsoft.com/en-us/defender-endpoint/tamper-protection-overview) | 2026-12-08 | 2026-12-26 |
| IAD-SEC-010 1.0.0 | Cloud protection is on in Microsoft Defender Antivirus | Medium | Microsoft | [cloud-protection-configure](https://learn.microsoft.com/en-us/defender-endpoint/cloud-protection-configure) | 2026-11-17 | 2026-12-26 |
| IAD-SEC-011 1.0.0 | Network protection is in block mode | Medium | Microsoft | [enable-network-protection](https://learn.microsoft.com/en-us/defender-endpoint/enable-network-protection) | 2026-12-14 | 2026-12-26 |
| IAD-SEC-012 1.0.0 | Potentially unwanted applications are blocked | Medium | Microsoft | [detect-block-potentially-unwanted-apps-microsoft-defender-antivirus](https://learn.microsoft.com/en-us/defender-endpoint/detect-block-potentially-unwanted-apps-microsoft-defender-antivirus) | 2026-12-05 | 2026-12-26 |
| IAD-SEC-013 1.0.0 | Windows devices are onboarded to Microsoft Defender for Endpoint | High | Microsoft | [deploy-edr](https://learn.microsoft.com/en-us/intune/device-configuration/endpoint-security/deploy-edr) | 2026-07-01 | 2026-12-26 |
| IAD-SEC-014 1.0.0 | The macOS firewall is on | Medium | Microsoft | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-SEC-015 1.0.0 | Microsoft Defender Antivirus is managed on macOS | Medium | Microsoft | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-SEC-016 1.0.0 | The members of the local groups are managed on Windows | Medium | Microsoft | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-SEC-017 1.0.0 | The macOS enrollment profiles use macOS LAPS | Medium | Microsoft | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-SEC-018 1.0.0 | No security policy uses the old format | Low | Microsoft | [configure-baselines](https://learn.microsoft.com/en-us/intune/device-security/security-baselines/configure-baselines) | 2026-12-08 | 2026-12-26 |

## Enrollment

| Rule | Title | Severity | Origin | Page | Page updated | Checked on |
| --- | --- | --- | --- | --- | --- | --- |
| IAD-ENR-001 1.0.0 | Enrollment with Android device administrator is off | High | Microsoft | [manage-device-administrator](https://learn.microsoft.com/en-us/intune/device-enrollment/android/manage-device-administrator) | 2026-07-01 | 2026-12-26 |
| IAD-ENR-002 1.0.0 | Users are told when a device is enrolled with their account | Medium | Microsoft | [ref-zero-trust-tenant](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-tenant) | 2026-07-01 | 2026-12-26 |
| IAD-ENR-003 1.1.0 | Windows devices enroll automatically | High | Microsoft | [ref-zero-trust-tenant](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-tenant) | 2026-07-01 | 2026-12-26 |
| IAD-ENR-004 1.0.0 | Users accept terms and conditions before enrollment | Low | Microsoft | [ref-zero-trust-tenant](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-tenant) | 2026-07-01 | 2026-12-26 |
| IAD-ENR-005 1.0.0 | Autopilot shows the Enrollment Status Page | Medium | Microsoft | [setup-status-page](https://learn.microsoft.com/en-us/intune/device-enrollment/windows/setup-status-page) | 2026-11-12 | 2026-12-26 |
| IAD-ENR-006 1.0.0 | Autopilot creates a standard user account | High | Microsoft | [profiles](https://learn.microsoft.com/en-us/autopilot/profiles) | 2026-11-12 | 2026-12-26 |

## Governance

| Rule | Title | Severity | Origin | Page | Page updated | Checked on |
| --- | --- | --- | --- | --- | --- | --- |
| IAD-GOV-001 1.0.0 | No old object is left without assignment | Low | Field | [assign-device-profile](https://learn.microsoft.com/en-us/intune/device-configuration/assign-device-profile) | 2026-07-24 | 2026-12-26 |
| IAD-GOV-002 1.0.0 | Scope tags separate the administrators | Low | Microsoft | [ref-zero-trust-tenant](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-tenant) | 2026-07-01 | 2026-12-26 |
| IAD-GOV-003 1.0.0 | Sensitive changes need a second administrator | High | Microsoft | [multi-admin-approval](https://learn.microsoft.com/en-us/intune/fundamentals/role-based-access-control/multi-admin-approval) | 2026-12-01 | 2026-12-26 |
| IAD-GOV-004 1.0.0 | No Intune role is given on all users or all devices | Medium | Microsoft | [overview](https://learn.microsoft.com/en-us/intune/fundamentals/role-based-access-control/overview) | 2026-05-21 | 2026-12-26 |
| IAD-GOV-005 1.0.0 | Few accounts have the Intune Administrator role | High | Microsoft | [overview](https://learn.microsoft.com/en-us/intune/fundamentals/role-based-access-control/overview) | 2026-05-21 | 2026-12-26 |
| IAD-GOV-006 1.0.0 | No setting has two values for the same target | Medium | Field | [assign-device-profile](https://learn.microsoft.com/en-us/intune/device-configuration/assign-device-profile) | 2026-07-24 | 2026-12-26 |
| IAD-GOV-007 1.0.0 | No assignment uses a deleted group | Low | Field | [assign-device-profile](https://learn.microsoft.com/en-us/intune/device-configuration/assign-device-profile) | 2026-07-24 | 2026-12-26 |

## Scripts

| Rule | Title | Severity | Origin | Page | Page updated | Checked on |
| --- | --- | --- | --- | --- | --- | --- |
| IAD-SCR-001 1.0.0 | No usual sign of a secret in the Windows PowerShell scripts | Critical | Microsoft | [run-powershell-scripts-windows](https://learn.microsoft.com/en-us/intune/device-management/tools/run-powershell-scripts-windows) | 2026-11-13 | 2026-12-26 |
| IAD-SCR-002 1.0.0 | No secret in remediations, compliance scripts and macOS scripts | Critical | Microsoft | [deploy-remediations](https://learn.microsoft.com/en-us/intune/device-management/tools/deploy-remediations) | 2026-11-14 | 2026-12-26 |

## Updates

| Rule | Title | Severity | Origin | Page | Page updated | Checked on |
| --- | --- | --- | --- | --- | --- | --- |
| IAD-UPD-001 1.0.0 | Each update ring has deadlines and a grace period | High | Microsoft | [wufb-compliancedeadlines](https://learn.microsoft.com/en-us/windows/deployment/update/wufb-compliancedeadlines) | 2026-11-21 | 2026-12-26 |
| IAD-UPD-002 1.0.0 | Apple updates use declarative management (DDM) | High | Microsoft | [apple](https://learn.microsoft.com/en-us/intune/device-updates/apple/) | 2026-11-12 | 2026-12-26 |
| IAD-UPD-003 1.0.0 | A Windows update policy is assigned | High | Microsoft | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-UPD-004 1.0.0 | An update policy is assigned on macOS | High | Microsoft | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-UPD-005 1.0.0 | An update policy is assigned on iOS/iPadOS | High | Microsoft | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-UPD-006 1.0.0 | The target Windows version is still supported * | High | Microsoft | [manage-feature-updates](https://learn.microsoft.com/en-us/intune/device-updates/windows/manage-feature-updates) | 2026-04-09 | 2026-12-26 |
| IAD-UPD-007 1.0.0 | No update ring is paused | Medium | Microsoft | [manage-update-rings](https://learn.microsoft.com/en-us/intune/device-updates/windows/manage-update-rings) | 2026-11-17 | 2026-12-26 |

## Questions

What Intune cannot say is asked. An answer never makes a rule compliant.

| Question | Text | Rules |
| --- | --- | --- |
| `windows.antivirus` | Which antivirus protects the Windows devices? | IAD-SEC-003, IAD-SEC-004, IAD-SEC-009, IAD-SEC-010, IAD-SEC-011, IAD-SEC-012 |
| `windows.firewall` | What manages the firewall of the Windows devices? | IAD-SEC-005 |
| `windows.encryption` | What encrypts the disks of the Windows devices? | IAD-SEC-001 |
| `windows.localAdmin` | What manages the password of the local administrator on Windows? | IAD-SEC-002 |
| `windows.updates` | What installs the Windows updates? | IAD-UPD-001, IAD-UPD-003 |
| `macos.antivirus` | Which antivirus protects the macOS devices? | IAD-SEC-015 |

## Data used

Names read in Microsoft Graph or in the Microsoft documentation.

| Fact | Kind | Type | Technical name |
| --- | --- | --- | --- |
| `windows.bitlocker.requireDeviceEncryption` | setting | EndpointSecurityPolicy | `device_vendor_msft_bitlocker_requiredeviceencryption` |
| `windows.defender.realtimeMonitoring` | setting | EndpointSecurityPolicy | `device_vendor_msft_policy_config_defender_allowrealtimemonitoring` |
| `windows.firewall.domainProfile` | setting | EndpointSecurityPolicy | `vendor_msft_firewall_mdmstore_domainprofile_enablefirewall` |
| `windows.firewall.privateProfile` | setting | EndpointSecurityPolicy | `vendor_msft_firewall_mdmstore_privateprofile_enablefirewall` |
| `windows.firewall.publicProfile` | setting | EndpointSecurityPolicy | `vendor_msft_firewall_mdmstore_publicprofile_enablefirewall` |
| `windows.asr.blockLsassTheft` | setting | EndpointSecurityPolicy | `device_vendor_msft_policy_config_defender_attacksurfacereductionrules_blockcredentialstealingfromwindowslocalsecurityauthoritysubsystem` |
| `windows.asr.blockVulnerableDrivers` | setting | EndpointSecurityPolicy | `device_vendor_msft_policy_config_defender_attacksurfacereductionrules_blockabuseofexploitedvulnerablesigneddrivers` |
| `windows.asr.blockWmiPersistence` | setting | EndpointSecurityPolicy | `device_vendor_msft_policy_config_defender_attacksurfacereductionrules_blockpersistencethroughwmieventsubscription` |
| `compliance.policy` | policyPerPlatform | CompliancePolicy | - |
| `windows.scripts.secretIndicator` | secretIndicator | PowerShellScript | - |
| `tenant.secureByDefault` | object | TenantSetting | `secureByDefault` |
| `compliance.windows.firewall` | object | CompliancePolicy | `activeFirewallRequired` |
| `compliance.windows.antivirus` | object | CompliancePolicy | `antivirusRequired` |
| `compliance.windows.antispyware` | object | CompliancePolicy | `antiSpywareRequired` |
| `compliance.windows.bitlocker` | object | CompliancePolicy | `bitLockerEnabled` |
| `compliance.windows.secureBoot` | object | CompliancePolicy | `secureBootEnabled` |
| `compliance.windows.codeIntegrity` | object | CompliancePolicy | `codeIntegrityEnabled` |
| `compliance.windows.riskScore` | object | CompliancePolicy | `deviceThreatProtectionRequiredSecurityLevel` |
| `connector.windows` | object | ThreatDefenseConnector | - |
| `compliance.ios.jailbreak` | object | CompliancePolicy | `securityBlockJailbrokenDevices` |
| `compliance.android.integrity` | object | CompliancePolicy | `securityRequireSafetyNetAttestationBasicIntegrity` |
| `compliance.minimumOs` | object | CompliancePolicy | `osMinimumVersion` |
| `compliance.macos.encryption` | object | CompliancePolicy | `storageRequireEncryption` |
| `windows.laps.backupDirectory` | setting | EndpointSecurityPolicy | `device_vendor_msft_laps_policies_backupdirectory` |
| `macos.fileVault` | setting | EndpointSecurityPolicy | `com.apple.mcx.filevault2_enable` |
| `windows.hello.use` | setting | EndpointSecurityPolicy | `device_vendor_msft_passportforwork_{tenantid}_policies_usepassportforwork` |
| `windows.hello.tenant` | object | EnrollmentSetting | - |
| `windows.baseline` | object | EndpointSecurityPolicy | - |
| `windows.defender.tamperProtection` | setting | EndpointSecurityPolicy | `vendor_msft_defender_configuration_tamperprotection_options` |
| `windows.defender.cloudProtection` | setting | EndpointSecurityPolicy | `device_vendor_msft_policy_config_defender_allowcloudprotection` |
| `windows.defender.networkProtection` | setting | EndpointSecurityPolicy | `device_vendor_msft_policy_config_defender_enablenetworkprotection` |
| `windows.defender.pua` | setting | EndpointSecurityPolicy | `device_vendor_msft_policy_config_defender_puaprotection` |
| `windows.edr` | object | EndpointSecurityPolicy | - |
| `windows.edr.template` | object | DeviceConfiguration | - |
| `macos.firewall` | setting | EndpointSecurityPolicy | `com.apple.security.firewall_enablefirewall` |
| `macos.antivirus` | object | EndpointSecurityPolicy | - |
| `macos.antivirus.catalog` | object | SettingsCatalogPolicy | - |
| `windows.localGroups` | object | EndpointSecurityPolicy | - |
| `macos.laps` | object | AppleEnrollmentToken | `adminAccountUserName` |
| `windows.legacyIntents` | object | EndpointSecurityIntent | - |
| `apple.pushCertificate` | object | ApplePushCertificate | `expirationDateTime` |
| `apple.enrollmentToken` | object | AppleEnrollmentToken | `tokenExpirationDateTime` |
| `apple.vppToken` | object | VppToken | `expirationDateTime` |
| `apple.vppState` | object | VppToken | `state` |
| `android.playSync` | object | AndroidEnterpriseBinding | `lastAppSyncStatus` |
| `connector.threatDefense` | object | ThreatDefenseConnector | `partnerState` |
| `connector.android` | object | ThreatDefenseConnector | - |
| `connector.certificate` | object | NdesConnector | `state` |
| `connector.domainJoin` | object | DomainJoinConnector | `state` |
| `companyPortal.contact` | object | CompanyPortalBranding | - |
| `companyPortal.email` | object | CompanyPortalBranding | - |
| `companyPortal.site` | object | CompanyPortalBranding | - |
| `tenant.cleanupRule` | object | TenantSetting | - |
| `tenant.cleanupSetting` | object | TenantSetting | - |
| `windows.healthMonitoring` | object | DeviceConfiguration | - |
| `objects.unassigned` | object | DeviceConfiguration | - |
| `scopeTag.custom` | object | ScopeTag | - |
| `multiAdminApproval` | object | MultiAdminApproval | - |
| `role.everyone` | object | RoleDefinition | `scopeType` |
| `objects.deletedGroup` | object | DeviceConfiguration | `$deletedGroup` |
| `android.deviceAdministrator` | object | TenantSetting | `androidDeviceAdministratorEnrollmentEnabled` |
| `enrollment.notification` | object | EnrollmentSetting | - |
| `termsAndConditions` | object | TermsAndConditions | - |
| `enrollmentStatusPage` | object | EnrollmentStatusPage | - |
| `autopilot.userType` | object | AutopilotProfile | `outOfBoxExperienceSetting.userType` |
| `ring.quality` | object | WindowsUpdateRing | `deadlineForQualityUpdatesInDays` |
| `ring.feature` | object | WindowsUpdateRing | `deadlineForFeatureUpdatesInDays` |
| `ring.grace` | object | WindowsUpdateRing | `deadlineGracePeriodInDays` |
| `apple.legacyUpdates` | object | DeviceConfiguration | - |
| `windows.updatePolicy` | object | WindowsUpdateRing | - |
| `windows.updateCatalog` | object | SettingsCatalogPolicy | - |
| `macos.updateCatalog` | object | SettingsCatalogPolicy | - |
| `macos.updateTemplate` | object | DeviceConfiguration | - |
| `ios.updateCatalog` | object | SettingsCatalogPolicy | - |
| `ios.updateTemplate` | object | DeviceConfiguration | - |
| `windows.featureVersion` | object | FeatureUpdateProfile | `endOfSupportDate` |
| `ring.qualityPaused` | object | WindowsUpdateRing | `qualityUpdatesPaused` |
| `ring.featurePaused` | object | WindowsUpdateRing | `featureUpdatesPaused` |
| `app.msi` | object | AppWithContent | - |
| `app.win32` | object | AppWithContent | - |
| `mam.ios` | object | AppProtectionPolicy | - |
| `mam.android` | object | AppProtectionPolicy | - |
| `mam.pin` | object | AppProtectionPolicy | `pinRequired` |
| `mam.backup` | object | AppProtectionPolicy | `dataBackupBlocked` |
| `mam.saveAs` | object | AppProtectionPolicy | `saveAsBlocked` |
| `mam.transfer` | object | AppProtectionPolicy | `allowedOutboundDataTransferDestinations` |
| `wip.policy` | object | WindowsInformationProtection | - |
| `wifi.security` | object | DeviceConfiguration | `wiFiSecurityType` |
| `macos.platformSso` | object | SettingsCatalogPolicy | - |
| `scripts.secretIndicator` | secretIndicator | Remediation | - |
| `ca.compliantDevice.all` | object | ConditionalAccessPolicy | - |
| `ca.compliantDevice.limits` | object | ConditionalAccessPolicy | `$caDeviceLimits` |
| `ca.protectedApp.all` | object | ConditionalAccessPolicy | - |
| `ca.protectedApp.limits` | object | ConditionalAccessPolicy | `$caAppLimits` |
| `mdm.scope` | object | MobilityScope | `appliesTo` |
