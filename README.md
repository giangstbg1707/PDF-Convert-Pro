# PDF Convert Pro

Offline desktop converter for the fixed inpatient service disclosure PDF template. Version 1.0.0-rc2. Source-only repository; never commit real patient documents, financial exports, identifiers, credentials or reports derived from real medical records.

## Build
GitHub Actions runs regression tests on Linux and Windows x64, including a synthetic 1000-row test, then builds a portable executable with PyInstaller, verifies conversion and actual GUI selection/button conversion at a compact viewport and simulated high Tk scaling, and checks the ZIP plus SHA-256. Download the Windows artifact only from a successful Actions run. No Python is needed on the target Windows machine.

The result is a technical release candidate, not a clinical or financial certification. Use the spreadsheet's evidence and review flags to check source data. No AI, API key or network is needed for conversion. See README_VI.md and THIRD_PARTY.md.
