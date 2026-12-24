@echo off
setlocal
rem Smart Intune Backup & Recovery GUI launcher. Requires PowerShell 7.5 or later.
set "PWSH=%ProgramFiles%\PowerShell\7\pwsh.exe"
if not exist "%PWSH%" (
  echo PowerShell 7 is required: %PWSH%
  pause
  exit /b 1
)
start "Smart Intune Backup & Recovery" "%PWSH%" -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0SmartM365-IntuneBackupRecovery-GUI.ps1" %*
exit /b 0