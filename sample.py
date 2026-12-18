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

# Standard and Strict namespace fixtures for the desktop compatibility checks.
from docx.oxml import OxmlElement
from openpyxl.chart import BarChart,Reference
from datetime import datetime
from zipfile import ZipFile,ZIP_DEFLATED
p=folder/'compat-check'
p.mkdir(exist_ok=True)
d=Document()
d.add_paragraph('BodyMarker')
d.sections[0].header.paragraphs[0].text='HeaderMarker'
d.sections[0].footer.paragraphs[0].text='FooterMarker'
d.add_paragraph('NumberedMarker',style='List Number')
d.add_paragraph('NextMarker',style='List Number')
d.add_paragraph('BulletMarker',style='List Bullet')
m=OxmlElement('m:oMath')
r=OxmlElement('m:r')
t=OxmlElement('m:t')
t.text='EquationMarker'
r.append(t);m.append(r)
d.add_paragraph()._p.append(m)
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
d.add_paragraph()._p.append(parse_xml(f'<m:oMath {nsdecls("m")}><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath>'))
from docx.opc.part import Part
from docx.opc.packuri import PackURI
from docx.opc.constants import RELATIONSHIP_TYPE as RT, CONTENT_TYPE as CT
footnotes = f'<w:footnotes {nsdecls("w")}><w:footnote w:id="1"><w:p><w:r><w:t>NoteMarker</w:t></w:r></w:p></w:footnote></w:footnotes>'
d.part.relate_to(Part(PackURI("/word/footnotes.xml"), CT.WML_FOOTNOTES, footnotes.encode(), d.part.package), RT.FOOTNOTES)
d.add_paragraph("Reference").add_run()._r.append(parse_xml(f'<w:footnoteReference {nsdecls("w")} w:id="1"/>'))
d._element.body.insert(-1, parse_xml(f'<w:sdt {nsdecls("w")}><w:sdtContent><w:p><w:r><w:t>ContentsMarker</w:t></w:r></w:p></w:sdtContent></w:sdt>'))
d.save(p/'features.docx')
b=Workbook()
s=b.active
s.append(['amount','rate','product','code'])
s.append([1200,0.25,'=A2*B2',123])
s['B2'].number_format="0%"
s['D2'].number_format='000000'
s['E2']=datetime(2026, 12, 15, 9, 5, 12)
s['E2'].number_format='yyyy-mm-dd hh:mm:ss'
s['A5']=1234.56
s['A5'].number_format='[$¥-804]#,##0.00'
s['B5']=0.125
s['B5'].number_format='0.00%'
s['C5']=3.5
s['C5'].number_format='[h]:mm:ss'
s['A3']='HiddenRow'
s.row_dimensions[3].hidden=True
s['F1']='HiddenColumn'
s.column_dimensions['F'].hidden=True
s['A4']='Merged';s.merge_cells('A4:B4')
s.add_image(ExcelImage(str(picture)),'H1')
c=BarChart();c.add_data(Reference(s,min_col=1,min_row=1,max_row=2),titles_from_data=True)
s.add_chart(c,'H8')
b.save(p/'features.xlsx')
for ext in ['docx','xlsx']:
 with ZipFile(p/('features.'+ext)) as z,ZipFile(p/('strict.'+ext),'w',ZIP_DEFLATED) as out:
  for name in z.namelist():
   raw=z.read(name)
   if name.endswith(('.xml','.rels')):
    for component in (b'wordprocessingml',b'spreadsheetml',b'officeDocument',b'drawingml'):
     raw=raw.replace(b'http://schemas.openxmlformats.org/'+component+b'/2006/',b'http://purl.oclc.org/ooxml/'+component+b'/')
   out.writestr(name,raw)

import xlwt
legacy = xlwt.Workbook()
data = legacy.add_sheet("明细")
data.write(0, 0, "中文")
data.write(0, 1, 0.25, xlwt.easyxf(num_format_str="0%"))
data.write(1, 0, "Hidden")
data.row(1).hidden = True
data.write(2, 0, "第三行")
data.write(2, 2, "Hidden column")
data.col(2).hidden = True
legacy.add_sheet("隐藏").visibility = 1
legacy.add_sheet("汇总").write(0, 0, "合计")
legacy.save(str(p / "legacy.xls"))

# Macro-enabled package types without any executable macro content.
for original, ext, mime in (
    (p/"features.docx", "docm", b"ms-word.document.macroEnabled"),
    (p/"features.xlsx", "xlsm", b"ms-excel.sheet.macroEnabled"),
    (folder/"shapes.pptx", "pptm", b"ms-powerpoint.presentation.macroEnabled"),
):
    if not original.exists():
        continue
    with ZipFile(original) as src, ZipFile(p / ("preview." + ext), "w", ZIP_DEFLATED) as dest:
        for k in src.namelist():
            raw = src.read(k)
            if k == "[Content_Types].xml":
                for old in [b"wordprocessingml.document", b"spreadsheetml.sheet", b"presentationml.presentation"]:
                    raw = raw.replace(b"openxmlformats-officedocument." + old + b".main+xml", mime + b".main+xml")
            dest.writestr(k, raw)
