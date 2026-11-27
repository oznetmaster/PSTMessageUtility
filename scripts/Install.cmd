@rem Copyright (c) 2026 Neil Colvin.
@rem Licensed under the MIT License. See LICENSE file in the project root for full license information.

@echo off
setlocal
set "setupPowerShell=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "setupPowerShell=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"
"%setupPowerShell%" -NoProfile -ExecutionPolicy RemoteSigned -File "%~dp0Install.ps1"
set "registrationResult=%ERRORLEVEL%"
if not "%registrationResult%"=="0" if not "%registrationResult%"=="3010" echo Installation failed. See the message above and the help guide.
pause
exit /b %registrationResult%
