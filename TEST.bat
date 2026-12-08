@echo off
setlocal
cd /d "%~dp0"
set PYTHONUTF8=1
if not exist ".venv\Scripts\python.exe" call SETUP.bat
if errorlevel 1 exit /b 1
".venv\Scripts\python.exe" tests\test_suite.py
exit /b %errorlevel%
