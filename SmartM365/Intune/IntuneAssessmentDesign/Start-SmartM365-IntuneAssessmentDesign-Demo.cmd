@echo off
setlocal
rem Smart Intune Assessment & Design launcher: demonstration with fictitious tenants. Requires PowerShell 7.5 or later.
set "PWSH=%ProgramFiles%\PowerShell\7\pwsh.exe"
if not exist "%PWSH%" (
  echo PowerShell 7 is required: %PWSH%
  pause
  exit /b 1
)
"%PWSH%" -NoProfile -NonInteractive -Command "exit [int]($PSVersionTable.PSVersion -lt [version]'7.5')"
if errorlevel 1 (
  echo PowerShell 7.5 or later is required. Update PowerShell 7, then start again.
  pause
  exit /b 1
)
start "Smart Intune Assessment & Design" "%PWSH%" -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0SmartM365-IntuneAssessmentDesign-GUI.ps1" -Demo %*
exit /b 0
