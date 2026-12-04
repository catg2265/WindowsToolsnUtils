@echo off
winget install --id Microsoft.Powershell --source winget
echo Starting script...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0main.ps1"
echo Script finished or crashed