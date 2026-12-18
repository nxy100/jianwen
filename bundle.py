from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED, ZIP_STORED
import lzma
from io import BytesIO
import sys
from importlib.util import find_spec
from shutil import which

root = Path(__file__).parent
python = Path(sys.base_prefix)
if sys.version_info[:2] != (3, 10) or sys.maxsize <= 2**32:
    raise SystemExit('Use 64-bit CPython 3.10 for the embedded runtime.')
modules_by_name = {}
for name in ('openpyxl', 'et_xmlfile', 'pymupdf'):
    spec = find_spec(name)
    if not spec:
        raise SystemExit(f'Missing dependency: {name}. Install requirements.txt first.')
    modules_by_name[name] = Path(spec.origin).parent.parent
git = Path(which('git') or 'git').resolve().parents[1] / 'mingw64'
if not (git / 'bin/antiword.exe').exists():
    raise SystemExit('Install Git for Windows with antiword and add git to PATH.')
stdlib = BytesIO()
with ZipFile(stdlib, 'w', ZIP_DEFLATED, compresslevel=9) as library:
    for path in (python / 'Lib').rglob('*.py'):
        relative = path.relative_to(python / 'Lib')
        if not set(relative.parts).intersection({'test', 'tests', 'site-packages', 'idlelib', 'tkinter', 'ensurepip', 'turtledemo'}):
            library.write(path, str(relative))

with ZipFile(root / 'engine.zip', 'w', ZIP_DEFLATED) as archive:
    archive.write(git / 'bin/antiword.exe', 'antiword.exe')
    archive.write(git / 'share/antiword/UTF-8.txt', 'UTF-8.txt')
    archive.writestr('python310.zip', stdlib.getvalue())
    archive.writestr('python310._pth', 'python310.zip\n.\nDLLs\n')
    for name in ['python.exe', 'python310.dll', 'python3.dll', 'vcruntime140.dll', 'vcruntime140_1.dll', 'LICENSE.txt']:
        archive.write(python / name, name)
    for path in (python / 'DLLs').iterdir():
        if path.suffix in {'.pyd', '.dll'} and not path.name.startswith(('_test', 'tk', 'tcl', '_tk', 'sqlite', '_sqlite', 'libcrypto', 'libssl', '_ssl', '_hashlib')):
            archive.write(path, 'DLLs/' + path.name)
    for label, names in [('excel', ['openpyxl', 'et_xmlfile']), ('pdf', ['pymupdf'])]:
        payload = BytesIO()
        with ZipFile(payload, 'w') as modules:
            for name in names:
                base = modules_by_name[name]
                for folder in [base / name, *base.glob(name + '-*.dist-info')]:
                    for path in sorted(folder.rglob('*')):
                        if path.is_file() and not {'__pycache__', 'mupdf-devel'}.intersection(path.parts):
                            modules.write(path, str(path.relative_to(base)))
        archive.writestr(label + '.xz', lzma.compress(payload.getvalue(), preset=7), ZIP_STORED)
