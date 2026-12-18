<#
.SYNOPSIS
    Enrollment configuration adapter (Enrollment Status Page). Export uses the Generic path; the default object is flagged by the catalog (priority 0) and is only updated during restore (L3).

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
Register-IbrAdapter -Name 'EnrollmentConfiguration'
