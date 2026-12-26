# Rules catalog

Rules version 0.1.0. The texts are written for this tool; each rule links to its Microsoft page.

| Rule | Title | Severity | Microsoft page | Page updated | Checked on |
| --- | --- | --- | --- | --- | --- |
| IAD-CMP-002 1.0.0 | A compliance policy is assigned for each managed platform | High | [ref-zero-trust-tenant](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-tenant) | 2026-07-01 | 2026-12-26 |
| IAD-SEC-001 1.0.0 | BitLocker is required and assigned on Windows | High | [encrypt-bitlocker-windows](https://learn.microsoft.com/en-us/intune/device-configuration/endpoint-security/encrypt-bitlocker-windows) | 2026-11-11 | 2026-12-26 |
| IAD-SEC-003 1.0.0 | The standard protection ASR rules are in Block mode | High | [attack-surface-reduction-rules-overview](https://learn.microsoft.com/en-us/defender-endpoint/attack-surface-reduction-rules-overview) | 2026-12-14 | 2026-12-26 |
| IAD-SEC-004 1.0.0 | Microsoft Defender Antivirus real-time protection is enforced on Windows | High | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-SEC-005 1.0.0 | Windows Firewall is on for the three network profiles | High | [ref-zero-trust-devices](https://learn.microsoft.com/en-us/intune/device-security/ref-zero-trust-devices) | 2026-07-01 | 2026-12-26 |
| IAD-SCR-001 1.0.0 | No usual sign of a secret in the Windows PowerShell scripts | Critical | [run-powershell-scripts-windows](https://learn.microsoft.com/en-us/intune/device-management/tools/run-powershell-scripts-windows) | 2026-11-13 | 2026-12-26 |

## Setting names

Status `Provisional`: name built from the Microsoft documentation, used on fictitious data only.

| Fact | Status | Technical name | Source |
| --- | --- | --- | --- |
| `windows.bitlocker.requireDeviceEncryption` | Provisional | `device_vendor_msft_bitlocker_requiredeviceencryption` | [page](https://learn.microsoft.com/en-us/intune/device-configuration/endpoint-security/encrypt-bitlocker-windows) |
| `windows.defender.realtimeMonitoring` | Provisional | `device_vendor_msft_policy_config_defender_allowrealtimemonitoring` | [page](https://learn.microsoft.com/en-us/windows/client-management/mdm/policy-csp-defender) |
| `windows.firewall.domainProfile` | Provisional | `vendor_msft_firewall_mdmstore_domainprofile_enablefirewall` | [page](https://learn.microsoft.com/en-us/intune/device-configuration/endpoint-security/ref-firewall-settings) |
| `windows.firewall.privateProfile` | Provisional | `vendor_msft_firewall_mdmstore_privateprofile_enablefirewall` | [page](https://learn.microsoft.com/en-us/intune/device-configuration/endpoint-security/ref-firewall-settings) |
| `windows.firewall.publicProfile` | Provisional | `vendor_msft_firewall_mdmstore_publicprofile_enablefirewall` | [page](https://learn.microsoft.com/en-us/intune/device-configuration/endpoint-security/ref-firewall-settings) |
| `windows.asr.blockLsassTheft` | Provisional | `device_vendor_msft_policy_config_defender_attacksurfacereductionrules_blockcredentialstealingfromwindowslocalsecurityauthoritysubsystem` | [page](https://learn.microsoft.com/en-us/defender-endpoint/attack-surface-reduction-rules-reference) |
| `windows.asr.blockVulnerableDrivers` | Provisional | `device_vendor_msft_policy_config_defender_attacksurfacereductionrules_blockabuseofexploitedvulnerablesigneddrivers` | [page](https://learn.microsoft.com/en-us/defender-endpoint/attack-surface-reduction-rules-reference) |
| `windows.asr.blockWmiPersistence` | Provisional | `device_vendor_msft_policy_config_defender_attacksurfacereductionrules_blockpersistencethroughwmieventsubscription` | [page](https://learn.microsoft.com/en-us/defender-endpoint/attack-surface-reduction-rules-reference) |
| `compliance.policy` | Confirmed | - | [page](https://learn.microsoft.com/en-us/graph/api/resources/intune-deviceconfig-devicecompliancepolicy?view=graph-rest-beta) |
| `windows.scripts.secretIndicator` | Confirmed | - | [page](https://learn.microsoft.com/en-us/intune/device-management/tools/run-powershell-scripts-windows) |
