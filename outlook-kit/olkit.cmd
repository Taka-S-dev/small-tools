@echo off
rem Entry point for cli.ps1. -ExecutionPolicy Bypass applies to this process only.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0cli.ps1" %*
exit /b %ERRORLEVEL%
