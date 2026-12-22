@echo off
cd /d "%~dp0CMM Quality Report Automation"

set "PY_EXE=python"
if exist "%~dp0.venv\Scripts\python.exe" set "PY_EXE=%~dp0.venv\Scripts\python.exe"
if exist "%~dp0CMM Quality Report Automation\.venv\Scripts\python.exe" set "PY_EXE=%~dp0CMM Quality Report Automation\.venv\Scripts\python.exe"

"%PY_EXE%" main.py --test
pause
