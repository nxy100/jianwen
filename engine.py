import io
import json
import re
import subprocess
import os
import sys
from pathlib import Path

sys.stdin.reconfigure(encoding='utf-8-sig')
output = sys.stdout
output.reconfigure(encoding='utf-8')
sys.stdout = sys.stderr


def unpack(label):
    import lzma
    import zipfile
    marker = Path(label + '.ready')
    if marker.exists():
        return
    with zipfile.ZipFile(io.BytesIO(lzma.decompress(Path(label + '.xz').read_bytes()))) as archive:
        archive.extractall()
    marker.touch()


class Sheets:
    def __init__(self, path):
        import lzma
        library = Path('excel.zip')
        if not library.exists():
            staging = library.with_suffix('.tmp')
            staging.write_bytes(lzma.decompress(Path('excel.xz').read_bytes()))
            staging.replace(library)
        sys.path.insert(0, str(library.resolve()))
        import openpyxl
        self.book = openpyxl.load_workbook(io.BytesIO(path.read_bytes()), rich_text=True)
        self.sheets = [sheet for sheet in self.book.worksheets if sheet.sheet_state == 'visible']
        if not self.sheets:
            raise ValueError('没有可见的工作表。')
        self.names = [sheet.title for sheet in self.sheets]

    def view(self, index, row, col, **options):
        from openpyxl.utils import get_column_letter
        from openpyxl.cell.cell import MergedCell
        sheet = self.sheets[index]
        cells = []
        for (number, column), cell in sheet._cells.items():
            if row < number <= row + 200 and col < column <= col + 26:
                if cell.value is not None or isinstance(cell, MergedCell):
                    value = getattr(cell.value, 'text', cell.value)
                    cells.append([number-row-1, column-col-1, '' if value is None else str(value),
                                  isinstance(cell, MergedCell) or sheet.protection.sheet and cell.protection.locked
                                  or hasattr(cell.value, 'ref')])
        return dict(names=self.names, cells=cells, columns=[get_column_letter(col+offset) for offset in range(1, 27)],
                    extent=sheet.calculate_dimension())

    def change(self, index, row, col, value, **options):
        from openpyxl.cell.cell import MergedCell
        cell = self.sheets[index].cell(row, col)
        if isinstance(cell, MergedCell) or (cell.parent.protection.sheet and cell.protection.locked) or hasattr(cell.value, 'ref'):
            raise ValueError('该单元格受保护或属于合并区域、数组公式。')
        if len(value) > 32767 or re.search(r'[\x00-\x08\x0b-\x0c\x0e-\x1f]', value):
            raise ValueError('内容过长或包含无效字符。')
        if not value:
            value = None
        elif value.startswith("'"):
            cell.value = value[1:]
            cell.data_type = 's'
            return {}
        elif cell.number_format != '@' and re.fullmatch(r'-?(0|[1-9]\d*)(\.\d+)?', value) and len(value) <= 15:
            value = float(value) if '.' in value else int(value)
        elif value.upper() in ('TRUE', 'FALSE') and cell.number_format != '@':
            value = value.upper() == 'TRUE'
        cell.value = value
        return {}

    def save(self, path):
        if self.book.calculation:
            self.book.calculation.fullCalcOnLoad = True
        self.book.save(path)


class Pages:
    def __init__(self, path):
        unpack('pdf')
        import pymupdf as pdf
        self.pdf = pdf
        self.doc = pdf.open(stream=path.read_bytes(), filetype='pdf')
        if self.doc.needs_pass or not len(self.doc):
            raise ValueError('无法打开加密或空白 PDF。')
        self.notes = []

    def layout(self):
        return dict(sizes=[[page.rect.width, page.rect.height] for page in self.doc])

    def view(self, index, zoom, **options):
        page = self.doc[index]
        size = page.rect
        scale = min(zoom * 1.75, 4200 / max(size.width, size.height))
        pixmap = page.get_pixmap(matrix=self.pdf.Matrix(scale, scale), alpha=False)
        pixmap.save(f'page-{os.getpid()}.png')
        return {}

    def change(self, index, x, y, value, **options):
        page = self.doc[index]
        if not self.doc.permissions & self.pdf.PDF_PERM_MODIFY:
            raise ValueError('此 PDF 限制修改。')
        width = self.pdf.Font('china-s').text_length(value, fontsize=12)
        if x + width > page.rect.width or y + 16 > page.rect.height:
            raise ValueError('文字超出页面，请缩短内容或换个位置。')
        anchor = self.pdf.Point(x, y+12) * page.derotation_matrix
        before = list(page.get_contents())
        page.insert_text(anchor, value, fontname='china-s', fontsize=12, color=(0.1, 0.22, 0.46), rotate=page.rotation)
        self.notes.append((index, before))
        return dict(undo=True)

    def undo(self, **options):
        index, refs = self.notes[-1]
        self.doc.xref_set_key(self.doc[index].xref, 'Contents', '[' + ' '.join(f'{ref} 0 R' for ref in refs) + ']')
        self.notes.pop()
        return dict(index=index, undo=bool(self.notes))

    def save(self, path):
        self.doc.save(path, garbage=3, deflate=True)


def read_markup(data):
    from html.parser import HTMLParser
    class DocumentText(HTMLParser):
        def __init__(self):
            super().__init__()
            self.parts = []
            self.hidden = 0

        def handle_starttag(self, tag, attrs):
            if tag in ('head', 'style', 'script'):
                self.hidden += 1
            if not self.hidden and tag in ('br', 'w:br', 'p', 'w:p', 'tr', 'div', 'li', 'h1', 'h2', 'h3'):
                self.parts.append('\n')

        def handle_endtag(self, tag):
            if tag in ('head', 'style', 'script'):
                self.hidden = max(0, self.hidden - 1)
            if tag in ('td', 'th', 'w:tc'):
                self.parts.append('\t')

        def handle_data(self, value):
            if not self.hidden and value.strip():
                self.parts.append(value)

    if data.startswith((b'\xff\xfe', b'\xfe\xff')):
        text = data.decode('utf-16')
    else:
        try:
            text = data.decode('utf-8-sig')
        except UnicodeDecodeError:
            text = data.decode('gb18030', errors='replace')
    parser = DocumentText()
    parser.feed(text)
    parser.close()
    return ''.join(parser.parts).strip()


def read_binary(source):
    result = subprocess.run([str(Path('antiword.exe').resolve()), '-m', 'UTF-8.txt', '-w', '0', source.name],
                            env=dict(os.environ, HOME=os.getcwd(), ANTIWORDHOME=os.getcwd()),
                            capture_output=True, timeout=30, creationflags=subprocess.CREATE_NO_WINDOW)
    if result.returncode or not result.stdout.strip():
        raise ValueError('未能提取 Word 正文。请检查文档是否加密、损坏或仅含扫描图片。')
    return result.stdout.decode('utf-8').strip()


def handle(request):
    global document
    op = request.pop('op')
    if op == 'importDoc':
        source = Path('legacy.doc')
        try:
            data = Path(request['path']).read_bytes()
            if data.removeprefix(b'\xef\xbb\xbf').lstrip().startswith(b'<') or data.startswith((b'\xff\xfe', b'\xfe\xff')):
                text = read_markup(data)
                if not text:
                    raise ValueError('此文档没有可提取的正文。')
                return dict(text=text)
            source.write_bytes(data)
            return dict(text=read_binary(source))
        finally:
            source.unlink(missing_ok=True)
    if op == 'open':
        path = Path(request.pop('path'))
        document = Pages(path) if path.suffix.lower() == '.pdf' else Sheets(path)
        return document.layout() if isinstance(document, Pages) else document.view(**request)
    if op == 'save':
        document.save(request['path'])
        return {}
    if op in ('view', 'change', 'undo'):
        return getattr(document, op)(**request)
    raise ValueError('无效的操作。')


document = None
for line in sys.stdin:
    try:
        result = handle(json.loads(line))
        print(json.dumps(result), file=output, flush=True)
    except Exception as error:
        print(json.dumps(dict(error=str(error) or type(error).__name__)), file=output, flush=True)
