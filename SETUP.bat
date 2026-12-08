@echo off
setlocal
cd /d "%~dp0"
set PYTHONUTF8=1
where py >nul 2>nul
if errorlevel 1 goto no_python
py -3.13 -c "import sys, tkinter; assert sys.maxsize > 2**32" >nul 2>nul
if errorlevel 1 goto no_python
if not exist ".venv\Scripts\python.exe" (
  py -3.13 -m venv .venv
  if errorlevel 1 goto fail
)
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r requirements.txt
if errorlevel 1 goto fail
".venv\Scripts\python.exe" -c "import fitz,pdfplumber,openpyxl,tkinter; print('Dependencies OK')"
if errorlevel 1 goto fail
echo Setup complete. Run RUN.bat. Internet is not needed to convert PDFs.
exit /b 0
:no_python
echo Install Python 3.13 x64 with Tcl/Tk from python.org first, then run SETUP.bat again.
exit /b 2
:fail
echo Setup failed. Check Internet, Python, and permissions. No PDF was uploaded.
exit /b 1
