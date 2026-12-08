# PDF Convert Pro

Offline desktop converter for the fixed inpatient service disclosure PDF template. Version 1.0.0-rc3. Source-only repository; never commit real patient documents, financial exports, identifiers, credentials or reports derived from real medical records.

## Build
GitHub Actions runs regression tests on Linux and Windows x64, including a synthetic 1000-row test, then builds a portable executable with PyInstaller, verifies conversion and actual GUI selection/button conversion at a compact viewport and simulated high Tk scaling, and checks the ZIP plus SHA-256. Download the Windows artifact only from a successful Actions run. No Python is needed on the target Windows machine.

The result is a technical release candidate, not a clinical or financial certification. Use the spreadsheet's evidence and review flags to check source data. No AI, API key or network is needed for conversion. See README_VI.md and THIRD_PARTY.md.

The first worksheet, Form_goc, reconstructs the fixed 33-column statement with editable source values, all 25 date slots, merged group/header rows, source header/footer text and landscape A4 print setup. The other worksheets are separate snapshots for audit, not synchronized with edits to the form. The exported workbook contains sensitive administrative data; keep it local. Images, handwritten signatures and exact PDF pagination are not reproduced.
