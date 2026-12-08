# Third-party components

The package contains original converter code and build scripts, not bundled third-party binaries or medical records. SETUP and BUILD install dependencies from the Python package index under their respective licenses. Review dependencies and your organization's policies before distributing a compiled package.

- PyMuPDF / MuPDF: dual-licensed AGPL-3.0 or commercial license. If distributing a combined application, evaluate applicable AGPL source/license obligations or obtain a suitable commercial license. See https://pymupdf.readthedocs.io/en/latest/about.html and https://artifex.com/licensing/.
- pdfplumber: MIT, https://github.com/jsvine/pdfplumber
- pdfminer.six: MIT, https://github.com/pdfminer/pdfminer.six
- openpyxl: MIT, https://openpyxl.readthedocs.io/
- pypdfium2 / PDFium: respective licenses and third-party notices included in distributions; https://github.com/pypdfium2-team/pypdfium2
- Python / Tcl/Tk / Pillow / cryptography / other transitive dependencies: inspect installed license files and upstream notices.
- PyInstaller: GPL with bootloader distribution exception; https://pyinstaller.org/en/stable/license.html

No third-party licenses are overridden by this package. This note is not legal advice. The Windows build is not signed or certified.
