@echo off
rem CD-Clean-Windows-GUI launcher - Author: Chapman Digital LLC
rem Works from any folder on any PC: %~dp0 is this file's own folder.
rem Running the app also repairs ChapmanDigital-Clean-Windows-GUI.lnk for the current location.
rem No arguments (double-click): open the window, without a console window.
rem With arguments (e.g. -Cli, -PassThru, -Interactive): run in this console so the output shows.
if not "%~1"=="" goto :cli
start "" "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0Source-CD-Clean-Windows-GUI.ps1"
exit /b
:cli
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%~dp0Source-CD-Clean-Windows-GUI.ps1" %*
exit /b %errorlevel%
