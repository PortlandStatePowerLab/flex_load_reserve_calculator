@echo off
rem FL Reserve Calculator - one-click setup.
rem Installs Python 3.12.10 (only if missing), the .venv with OCHRE, and the simulation homes.
rem A pop-up reports the result; the window stays open only if setup failed.
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Code\Setup\install.ps1"
if errorlevel 1 pause
