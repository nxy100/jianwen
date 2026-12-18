from pathlib import Path
import sys

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw
from openpyxl import Workbook
import pymupdf

folder = Path(sys.argv[1])
folder.mkdir(parents=True, exist_ok=True)

icon = Image.new("RGB", (330, 82), "#e8eff9")
canvas = ImageDraw.Draw(icon)
canvas.rounded_rectangle((22, 16, 74, 66), radius=11, fill="#355d85")
canvas.line([(35, 40), (45, 50), (61, 32)], fill="#ffffff", width=4, joint="curve")
for i, width in enumerate((192, 138, 165)):
    top = 24 + 15 * i
    canvas.rounded_rectangle((94, top, 94 + width, top + 4), radius=2, fill="#91a9bf")
picture = folder / "check-card.png"
icon.save(picture)

doc = Document()
doc.sections[0].header.paragraphs[0].text = "项目办公室"
style = doc.styles["Normal"]
style.font.name = "Times New Roman"
style.font.size = Pt(12)
style.paragraph_format.space_after = Pt(8)
doc.add_heading("会议纪要", 0)
memo = doc.add_paragraph()
memo.add_run("文档状态：")
memo.add_run("待审阅").bold = True
memo.add_run("。请核对任务和交付时间。")
doc.add_paragraph("本次会议确认了文档编辑、表格内文字修订，以及交付前的复查安排。")
table = doc.add_table(rows=3, cols=2)
table.style = "Table Grid"
for row, values in zip(table.rows, (("任务", "时间"), ("确认内容", "周四下午"), ("提交终稿", "下周一"))):
    for cell, text in zip(row.cells, values):
        cell.text = text
doc.add_paragraph()
doc.add_picture(str(picture), width=Inches(3.15))
doc.add_paragraph("如有调整，请在下次会议前补充。")
doc.save(folder / "会议纪要.docx")

book = Workbook()
sheet = book.active
sheet.title = "账目"
sheet.append(["支出", "数值", "总计"])
sheet.append(["午餐", 32, "=SUM(B2:B3)"])
sheet.append(["交通", 8])
book.create_sheet("记录")["AC222"] = "测试"
book.save(folder / "账目.xlsx")

with pymupdf.open() as pdf:
    for text in ("第一页", "第二页"):
        page = pdf.new_page(width=595, height=842)
        page.insert_text((50, 75), text, fontsize=20, fontname="china-s")
    pdf.save(folder / "阅读.pdf")

# Extra fixtures for the native XLSX/PDF editors.
from openpyxl.styles import Protection, Font
from openpyxl.drawing.image import Image as ExcelImage

book = Workbook()
sheet = book.active
sheet["A1"] = "初始"
sheet["A1"].font = Font(bold=True)
sheet["A2"] = 2
sheet["B2"] = 15
sheet["B2"].number_format = "#,##0"
sheet["C2"] = "=SUM(A2:B2)"
sheet["A4"] = "合并"
sheet.merge_cells("A4:C4")
sheet["C5"].number_format = "@"
sheet.add_image(ExcelImage(str(picture)), "G5")
protected = book.create_sheet("受保护")
protected["A1"] = "禁止"
protected.protection.sheet = True
protected["B1"].protection = Protection(locked=False)
hidden = book.create_sheet("隐藏")
hidden.sheet_state = "hidden"
hidden["D9"] = "abc"
book.save(folder / "check-edit.xlsx")

with pymupdf.open() as pdf:
    for angle in (0, 90, 180, 270):
        page = pdf.new_page(width=595, height=842)
        page.insert_text((60, 40), "sample " + str(angle))
        page.set_cropbox(pymupdf.Rect(12, 17, 561, 810))
        page.set_rotation(angle)
    pdf.save(folder / "rotation.pdf", garbage=4, deflate=True, use_objstms=1)
