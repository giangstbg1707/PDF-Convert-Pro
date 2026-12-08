@echo off
setlocal
cd /d "%~dp0"
set PYTHONUTF8=1
if not exist ".venv\Scripts\python.exe" call SETUP.bat
if errorlevel 1 goto fail
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r requirements-build.txt
if errorlevel 1 goto fail
".venv\Scripts\python.exe" tests\test_suite.py
if errorlevel 1 goto fail
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean --windowed --onedir --name PDFConvertPro --collect-all pymupdf --collect-all pdfplumber --collect-all pdfminer --collect-all pypdfium2 --collect-all pypdfium2_raw main.py
if errorlevel 1 goto fail
if not exist "dist\PDFConvertPro\PDFConvertPro.exe" goto fail
if not exist "_build_smoke" mkdir "_build_smoke"
del /q "_build_smoke\test.pdf" "_build_smoke\test.xlsx" "_build_smoke\result.json" >nul 2>nul
".venv\Scripts\python.exe" -c "import sys;sys.path.insert(0,'tests');from fixtures import make_pdf;make_pdf('_build_smoke/test.pdf',wrap=True)"
if errorlevel 1 goto fail
start "" /wait "%CD%\dist\PDFConvertPro\PDFConvertPro.exe" --smoke "%CD%\_build_smoke\test.pdf" "%CD%\_build_smoke\test.xlsx" "%CD%\_build_smoke\result.json"
if errorlevel 1 goto fail
".venv\Scripts\python.exe" -c "import json;from pathlib import Path;from openpyxl import load_workbook;x=json.loads(Path('_build_smoke/result.json').read_text(encoding='utf-8'));assert x['ok'] and x['rows']==5;w=load_workbook('_build_smoke/test.xlsx',data_only=True);assert w['Du_lieu']['G5'].value==.00019;assert w.active.title=='Form_goc' and w['Form_goc'].max_column==33;w.close();print('EXE smoke test passed')"
if errorlevel 1 goto fail
copy /y README_VI.md "dist\PDFConvertPro\README_VI.md" >nul
if errorlevel 1 goto fail
copy /y THIRD_PARTY.md "dist\PDFConvertPro\THIRD_PARTY.md" >nul
if errorlevel 1 goto fail
powershell -NoProfile -Command "Compress-Archive -Path 'dist\PDFConvertPro' -DestinationPath 'PDFConvertPro_Windows_x64.zip' -Force"
if errorlevel 1 goto fail
echo Build completed: dist\PDFConvertPro\PDFConvertPro.exe
echo Portable package: PDFConvertPro_Windows_x64.zip
echo Keep the whole folder together. No Python is required for the packaged app.
exit /b 0
:fail
echo Build or smoke test failed. Do NOT distribute the generated EXE as verified.
exit /b 1
