@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0refresh-portal.ps1"
set "refreshExitCode=%errorlevel%"
if not "%refreshExitCode%"=="0" echo Refresh or Git publishing failed. Review the error above.
pause
exit /b %refreshExitCode%
