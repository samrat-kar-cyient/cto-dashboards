@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0refresh-portal.ps1"
set "refreshExitCode=%errorlevel%"
if not "%refreshExitCode%"=="0" echo Refresh failed. Review the error above before publishing.
pause
exit /b %refreshExitCode%
