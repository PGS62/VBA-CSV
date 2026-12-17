@echo off
rem Installs the CSVReadWrite Excel add-in for the current user. Close Excel first.
rem Runs Install.ps1, in the same folder; see the comments there for what it does.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install.ps1"
echo.
pause
