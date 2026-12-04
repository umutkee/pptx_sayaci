@echo off
setlocal
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0PPTX_Sayaci.ps1"
if errorlevel 1 pause
