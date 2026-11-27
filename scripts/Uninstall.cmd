@rem Copyright (c) 2026 Neil Colvin.
@rem Licensed under the MIT License. See LICENSE file in the project root for full license information.

@echo off
setlocal
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy RemoteSigned -File "%~dp0Set-OutlookLauncher.ps1" -Uninstall
set "registrationResult=%ERRORLEVEL%"
if not "%registrationResult%"=="0" echo Uninstallation failed. See the message above and the help guide.
pause
exit /b %registrationResult%
