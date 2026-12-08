"""Reject non-source tracked files; do not include patient data in CI."""
from pathlib import Path
import subprocess

ROOT = Path(__file__).resolve().parents[1]
EXACT = {'.gitignore', '.gitattributes', 'requirements.txt', 'requirements-build.txt',
         'PUBLISH_GITHUB.ps1'}

def permitted(s):
    p = Path(s)
    if s in EXACT:
        return True
    if len(p.parts) == 1:
        return p.suffix in {'.py', '.md', '.bat'}
    if p.parts[0] in {'tests','tools'} and p.suffix == '.py':
        return len(p.parts) == 2
    if p.parts[:2] == ('.github','workflows') and len(p.parts) == 3:
        return p.suffix in {'.yml','.yaml'}
    return False

def main():
    raw = subprocess.check_output(['git','ls-files','-z'], cwd=ROOT)
    paths = raw.decode('utf-8').split('\0')
    files = [s for s in paths if s]
    if not files:
        raise SystemExit('No tracked files found. Stage the approved source first.')
    for s in files:
        p = ROOT / s
        if not permitted(s) or not p.is_file() or p.is_symlink() or p.stat().st_size > 500_000:
            raise SystemExit(f'Refusing unexpected CI input: {s}')
        content = p.read_bytes()
        if b'\0' in content or (b'%P' + b'DF-') in content:
            raise SystemExit(f'Binary/PDF signature in tracked file: {s}')
        content.decode('utf-8-sig')
    print(f'Source-only guard passed: {len(files)} tracked UTF-8 files.')

if __name__ == '__main__':
    main()
