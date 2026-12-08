"""Validate the Windows build ZIP and emit verifiable provenance (no patient PDFs)."""
from pathlib import Path
import hashlib
import json
import os
import platform
import sys
import zipfile
from datetime import datetime, timezone

ROOT = Path(__file__).resolve().parents[1]

def sha256(p):
    h = hashlib.sha256()
    with p.open('rb') as f:
        for chunk in iter(lambda: f.read(1024*1024), b''):
            h.update(chunk)
    return h.hexdigest()

def main():
    package = ROOT/'PDFConvertPro_Windows_x64.zip'
    smoke = ROOT/'_build_smoke'/'result.json'
    result = json.loads(smoke.read_text(encoding='utf-8'))
    if result.get('ok') is not True or result.get('rows') != 5:
        raise SystemExit('EXE conversion smoke did not pass')
    gui=json.loads((ROOT/'_build_smoke'/'gui-result.json').read_text(encoding='utf-8'))
    if gui.get('ok') is not True or gui.get('layout_checked') is not True or gui.get('gui_conversion_checked') is not True or gui.get('rows')!=5 or gui.get('version')!='1.0.0-rc3':
        raise SystemExit('Interactive GUI conversion/layout smoke did not pass')
    if not package.is_file():
        raise SystemExit('Missing portable ZIP')
    with zipfile.ZipFile(package) as z:
        if z.testzip() is not None:
            raise SystemExit('Portable ZIP failed CRC verification')
        names = [n.replace('\\','/') for n in z.namelist()]
        exe = 'PDFConvertPro/PDFConvertPro.exe'
        if exe not in names or not any(n.startswith('PDFConvertPro/_internal/') and not n.endswith('/') for n in names):
            raise SystemExit('Expected EXE or runtime missing')
        if len(set(names)) != len(names):
            raise SystemExit('Duplicate archive member')
        if any(n.startswith('/') or '..' in n.split('/') or ':' in n for n in names):
            raise SystemExit('Unsafe archive path')
        if any(Path(n).suffix.lower() in {'.pdf','.xlsx','.xls','.csv','.pfx','.key'} for n in names):
            raise SystemExit('Unexpected document or key in portable ZIP')
        with z.open(exe) as f:
            if f.read(2) != b'MZ':
                raise SystemExit('Expected Windows PE executable')
    evidence = ROOT/'ci-evidence'
    evidence.mkdir(exist_ok=True)
    digest = sha256(package)
    manifest = {'version': '1.0.0-rc3', 'state':'TECHNICAL_RC_ONLY',
                'repository':os.getenv('GITHUB_REPOSITORY'), 'commit':os.getenv('GITHUB_SHA'),
                'run_id':os.getenv('GITHUB_RUN_ID'), 'run_attempt':os.getenv('GITHUB_RUN_ATTEMPT'),
                'runner_os':platform.platform(), 'python':sys.version.split()[0],
                'utc':datetime.now(timezone.utc).isoformat(),
                'package':package.name, 'sha256':digest, 'bytes':package.stat().st_size,
                'zip_crc_ok':True, 'exe_conversion_smoke':result,
                'windows_gui_smoke':gui, 'signed':False,
                'production_approved':False, 'test_inputs':'synthetic only'}
    (evidence/'release_manifest.json').write_text(json.dumps(manifest,indent=2,ensure_ascii=False)+'\n',encoding='utf-8')
    (evidence/'SHA256SUMS.txt').write_text(f'{digest}  {package.name}\n',encoding='ascii')
    print(json.dumps(manifest,indent=2,ensure_ascii=False))

if __name__ == '__main__':
    main()
