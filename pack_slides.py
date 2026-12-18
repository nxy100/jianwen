from io import BytesIO
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

root = Path(__file__).parent
with ZipFile(root / 'slides.zip', 'w', ZIP_DEFLATED, compresslevel=9) as archive:
    for path in sorted((root / 'slides').glob('*.jar')):
        jar = BytesIO()
        with ZipFile(path) as original, ZipFile(jar, 'w') as unpacked:
            for entry in original.namelist():
                if not entry.endswith('/'):
                    unpacked.writestr(entry, original.read(entry))
        archive.writestr(path.name, jar.getvalue())
    archive.write(root / 'slides/Slides.class', 'Slides.class')
