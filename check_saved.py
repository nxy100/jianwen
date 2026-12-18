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

import openpyxl
import pymupdf

book = openpyxl.load_workbook(folder / "test-check-edit.xlsx")
sheet = book.active
assert sheet["A1"].value == "修改" and sheet["A1"].font.bold
assert sheet["C2"].value == "=SUM(A2:B2)" and sheet["B2"].number_format == "#,##0"
assert sheet["B2"].value == 41 and sheet["B8"].value == "=SUM(A2:B2)"
assert sheet["C5"].value == "0012" and sheet["C9"].value is True
assert sheet["AA12"].value == "中文" and len(sheet._images) == 1
assert "A4:C4" in sheet.merged_cells and sheet["A4"].value == "合并"
assert book.worksheets[1]["B1"].value == "允许" and book.worksheets[1]["A1"].value == "禁止"
assert book.worksheets[2].sheet_state == "hidden" and book.worksheets[2]["D9"].value == "abc"
with ZipFile(folder / "check-edit.xlsx") as before, ZipFile(folder / "test-check-edit.xlsx") as after:
    for entry in before.namelist():
        if entry not in ("xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml", "xl/workbook.xml"):
            assert before.read(entry) == after.read(entry), entry
print("PASS formulas, text cells, styles, merged cells, protection, images and hidden sheets")

for name in ("阅读.pdf", "rotation.pdf"):
    with pymupdf.open(folder / name) as before, pymupdf.open(folder / ("test-" + name)) as after:
        assert len(before) == len(after)
        for old, page in zip(before, after):
            assert old.rotation == page.rotation and old.rect == page.rect
            assert old.get_text().strip() in page.get_text()
            assert "撤销" not in page.get_text()
            boxes = page.search_for("已确认")
            assert len(boxes) == 1
            position = boxes[0] * page.rotation_matrix
            assert abs(position.x0 - 60) < 2 and abs(position.y0 - 90) < 6, position
print("PASS PDF text, undo, repeated saves, crop boxes and four page rotations")

from xml.etree import ElementTree as ET
compat = folder / "compat-check"
if compat.exists():
    for name in ("features", "strict"):
        with ZipFile(compat / (name + ".docx")) as before, ZipFile(compat / ("edited-" + name + ".docx")) as after:
            part = "word/document.xml"
            assert all(before.read(k) == after.read(k) for k in before.namelist() if k != part)
            root = ET.fromstring(after.read(part))
            assert root.tag == ET.fromstring(before.read(part)).tag
            assert len(root.findall(".//{*}oMath")) == 2
            assert "BodyMarker edited" in "".join(root.itertext())
            assert "1.NumberedMarker" not in "".join(root.itertext())
        with ZipFile(compat / (name + ".xlsx")) as before, ZipFile(compat / ("edited-" + name + ".xlsx")) as after:
            part = "xl/worksheets/sheet1.xml"
            assert all(before.read(k) == after.read(k) for k in before.namelist() if k not in (part, "xl/workbook.xml"))
            root = ET.fromstring(after.read(part))
            assert root.tag == ET.fromstring(before.read(part)).tag
            cells = {cell.get("r"): cell for cell in root.findall(".//{*}c")}
            assert cells["B2"].find("{*}v").text == "0.375"
            assert cells["A5"].find("{*}v").text == "2456.78"
            assert "HiddenRow" in "".join(cells["A3"].itertext()) and "HiddenColumn" in "".join(cells["F1"].itertext())
            assert "after-hidden" in "".join(cells["D5"].itertext())
    saved = openpyxl.load_workbook(compat / "edited-features.xlsx").active
    assert saved["B2"].value == 0.375 and saved["B2"].number_format == "0%"
    assert saved["C2"].value == "=A2*B2" and saved["D2"].value == 123
    assert str(saved["E2"].value) == "2026-12-16 10:01:02"
    assert saved.row_dimensions[3].hidden and saved.column_dimensions["F"].hidden
    assert len(saved._images) == 1 and len(saved._charts) == 1
    print("PASS Strict namespaces, figures, equations, headers, correct edit coordinates and numeric values")
