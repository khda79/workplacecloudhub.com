# Coverage matrix

Version 0.1.0 reads no tenant: the endpoints and permissions below prepare the later collection. Only read permissions are listed.

| Id | Type | Endpoint (beta) | Permission |
| --- | --- | --- | --- |
| 1 | Scope tags | `/deviceManagement/roleScopeTags` | `DeviceManagementRBAC.Read.All` |
| 2 | Assignment filters | `/deviceManagement/assignmentFilters` | `DeviceManagementConfiguration.Read.All` |
| 12 | Compliance policies | `/deviceManagement/deviceCompliancePolicies` | `DeviceManagementConfiguration.Read.All` |
| 16 | Endpoint security policies | `/deviceManagement/configurationPolicies` | `DeviceManagementConfiguration.Read.All` |
| 18 | Windows PowerShell scripts | `/deviceManagement/deviceManagementScripts` | `DeviceManagementScripts.Read.All` |

## Not read yet

- Device configuration profiles (templates)
- Settings Catalog policies
- Administrative templates
- Settings Catalog compliance policies
- Legacy endpoint security policies and baselines
- Every other Intune type (31 types of the coverage matrix)

## Never stored

- Script contents and secret values.
- Devices, users and group members.
