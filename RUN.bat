@echo off
setlocal
cd /d "%~dp0"
set PYTHONUTF8=1
if not exist ".venv\Scripts\pythonw.exe" (
 echo Run SETUP.bat first to install the local dependencies.
 pause
 exit /b 1
)
".venv\Scripts\python.exe" -c "import fitz,pdfplumber,openpyxl,tkinter" >nul 2>nul
if errorlevel 1 (
 echo Dependencies are incomplete. Run SETUP.bat again.
 pause
 exit /b 1
)
start "" ".venv\Scripts\pythonw.exe" "%CD%\main.py"
