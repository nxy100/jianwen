from pathlib import Path
import sys
from zipfile import ZipFile

from docx import Document

folder = Path(sys.argv[1])
original = folder / "会议纪要.docx"
edited = folder / "会议纪要-已编辑.docx"
reader = Document(edited)
assert any(run.text == "已审阅" and run.bold for p in reader.paragraphs for run in p.runs)
assert reader.tables[0].cell(1, 1).text == "周五上午"
assert reader.paragraphs[-1].text == "补充说明：本次修改已确认。"
assert reader.sections[0].header.paragraphs[0].text == "项目办公室"
assert len(reader.inline_shapes) == 1
with ZipFile(original) as before, ZipFile(edited) as after:
    assert before.testzip() is None and after.testzip() is None
    assert set(before.namelist()) == set(after.namelist())
    for entry in before.namelist():
        if entry != "word/document.xml":
            assert before.read(entry) == after.read(entry), entry
assert Document(folder / "新建文档.docx").paragraphs[0].text == "用简文新建的 Word 文档。"
print("PASS independent python-docx reader and byte comparison of unchanged parts.")
