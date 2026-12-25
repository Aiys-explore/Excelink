@echo off
setlocal
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0Excelink.ps1" -Mode Restore
set "rc=%errorlevel%"
if not "%rc%"=="0" echo Restore failed. Please check the message above.
pause
exit /b %rc%
