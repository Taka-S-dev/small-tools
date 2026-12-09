@echo off
rem Opens the outlook-kit window. -ExecutionPolicy Bypass applies to this process only.
start "" powershell -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0gui.ps1"
