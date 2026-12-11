@echo off
rem FL Reserve Calculator - one-click setup.
rem Checks for Python 3.12.10, installs OCHRE and the packages in a .venv, and downloads the simulation homes.
rem A small progress window shows the steps; no console window stays open.
cd /d "%~dp0"
start "" conhost.exe --headless powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Code\Setup\install.ps1"