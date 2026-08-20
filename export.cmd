@echo off
if "%~1"=="--" shift
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\run-node.ps1" export %*
exit /b %ERRORLEVEL%
