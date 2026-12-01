#!/usr/bin/env python3
"""The fidelity corpus: documents, a workbook and a deck with the features a round trip can lose.

    pip install python-docx==1.2.0 odfpy==1.4.1 openpyxl==3.1.5 python-pptx==1.0.2
    python3 tests/bench/make_corpus.py test-results/corpus

Generated, not committed: no binaries in the repository.
"""
import struct
import sys
import zlib
from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from odf.opendocument import OpenDocumentText
from odf.style import ParagraphProperties, Style, TableColumnProperties, TextProperties
from odf.table import Table, TableCell, TableColumn, TableRow
from odf.text import H, List, ListItem, P, Span
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

out = Path(sys.argv[1] if len(sys.argv) > 1 else "test-results/corpus")
out.mkdir(parents=True, exist_ok=True)


def png(width: int, height: int) -> bytes:
    """A small gradient PNG, made without an imaging library."""
    raw = b"".join(b"\x00" + b"".join(bytes((x * 255 // width, y * 255 // height, 160)) for x in range(width)) for y in range(height))

    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF)

    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)) + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b"")


LOREM = (
    "Collaborative editing lets several people work in one document at the same time. "
    "Each change travels to everyone else within a moment, and the document is saved without anyone asking. "
)

# 1. Styles, emphasis and lists
d = Document()
d.add_heading("Quarterly plan", level=0)
d.add_heading("Goals", level=1)
p = d.add_paragraph("The plan has ")
p.add_run("bold").bold = True
p.add_run(", ")
p.add_run("italic").italic = True
p.add_run(", ")
p.add_run("underlined").underline = True
p.add_run(" and ")
r = p.add_run("coloured")
r.font.color.rgb = RGBColor(0xD9, 0x77, 0x06)
p.add_run(" words.")
for item in ("Ship the pilot", "Measure memory", "Write the report"):
    d.add_paragraph(item, style="List Bullet")
d.add_heading("Steps", level=2)
for item in ("Order the server", "Restore the backup", "Point DNS at it"):
    d.add_paragraph(item, style="List Number")
d.save(out / "styles-and-lists.docx")

# 2. A table with a header row and a merged cell
d = Document()
d.add_heading("Budget", level=1)
t = d.add_table(rows=4, cols=3)
t.style = "Table Grid"
t.alignment = WD_TABLE_ALIGNMENT.CENTER
for i, h in enumerate(("Item", "Monthly", "Notes")):
    t.cell(0, i).text = h
    t.cell(0, i).paragraphs[0].runs[0].bold = True
rows = [("VPS-2", "$10.00", "4 vCore, 8 GB"), ("Backups", "$2.00", "B2, encrypted"), ("Total", "$12.00", "")]
for r_i, row in enumerate(rows, start=1):
    for c_i, v in enumerate(row):
        t.cell(r_i, c_i).text = v
t.cell(3, 1).merge(t.cell(3, 2))
d.add_paragraph("Prices exclude tax.")
d.save(out / "table.docx")

# 3. An inline picture
img = out / "_picture.png"
img.write_bytes(png(240, 120))
d = Document()
d.add_paragraph("A picture follows.")
d.add_picture(str(img), width=Inches(3))
d.add_paragraph("And text after it.")
d.save(out / "picture.docx")
img.unlink()

# 4. Comments
d = Document()
p = d.add_paragraph("This sentence has a comment on it.")
d.add_comment(p.runs, text="Check this figure before the meeting.", author="Olive Owner", initials="OO")
d.add_paragraph("This one doesn't.")
d.save(out / "comments.docx")

# 5. Long: pagination over several pages
d = Document()
d.add_heading("A long report", level=0)
for section in range(1, 6):
    d.add_heading(f"Section {section}", level=1)
    for _ in range(8):
        para = d.add_paragraph(LOREM * 3)
        para.paragraph_format.space_after = Pt(8)
d.save(out / "long.docx")


def revision(kind: str, rid: int, text: str):
    """A tracked insertion (w:ins) or deletion (w:del) of one run, as a reviewer left it."""
    change = OxmlElement(f"w:{kind}")
    change.set(qn("w:id"), str(rid))
    change.set(qn("w:author"), "Eddie Editor")
    change.set(qn("w:date"), "2026-11-02T09:00:00Z")
    run = OxmlElement("w:r")
    t = OxmlElement("w:delText" if kind == "del" else "w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    run.append(t)
    change.append(run)
    return change


# 6. Tracked changes, left unaccepted: one deletion and one insertion
d = Document()
p = d.add_paragraph("The meeting is on ")
p._p.append(revision("del", 1, "Monday"))
p._p.append(revision("ins", 2, "Tuesday"))
p.add_run(" at ten.")
d.add_paragraph("Nothing changed in this paragraph.")
d.save(out / "tracked-changes.docx")

# 7. OpenDocument text: heading, emphasis, list, table
doc = OpenDocumentText()
bold = Style(name="Bold", family="text")
bold.addElement(TextProperties(fontweight="bold"))
doc.automaticstyles.addElement(bold)
wide = Style(name="Wide", family="table-column")
wide.addElement(TableColumnProperties(columnwidth="2in"))
doc.automaticstyles.addElement(wide)
centered = Style(name="Centered", family="paragraph")
centered.addElement(ParagraphProperties(textalign="center"))
doc.automaticstyles.addElement(centered)
doc.text.addElement(H(outlinelevel=1, text="Workshop notes"))
para = P(text="OpenDocument with ")
para.addElement(Span(stylename=bold, text="bold"))
para.addText(" text.")
doc.text.addElement(para)
lst = List()
for item in ("First point", "Second point"):
    li = ListItem()
    li.addElement(P(text=item))
    lst.addElement(li)
doc.text.addElement(lst)
table = Table(name="Scores")
table.addElement(TableColumn(numbercolumnsrepeated=2, stylename=wide))
for row in (("Team", "Score"), ("Blue", "12"), ("Amber", "15")):
    tr = TableRow()
    for v in row:
        tc = TableCell()
        tc.addElement(P(text=v))
        tr.addElement(tc)
    table.addElement(tr)
doc.text.addElement(table)
doc.text.addElement(P(stylename=centered, text="Centred closing line."))
doc.save(str(out / "notes.odt"))

# 8. A workbook: formulas, number formats, a merged cell, a comment, conditional formatting,
#    validation, a defined name, frozen panes, a chart, and a second sheet that refers to the first
wb = Workbook()
ws = wb.active
ws.title = "Budget"
ws.append(["Item", "Qty", "Price", "Total"])
for c in ws[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="DDEBF7")
for i, (item, qty, price) in enumerate([("VPS-2", 1, 10), ("Backups", 1, 2), ("Domains", 3, 12.5)], start=2):
    ws.append([item, qty, price, f"=B{i}*C{i}"])
    ws[f"C{i}"].number_format = '"$"#,##0.00'
    ws[f"D{i}"].number_format = '"$"#,##0.00'
ws["A5"] = "Total"
ws["A5"].font = Font(bold=True)
ws["D5"] = "=SUM(D2:D4)"
ws["D5"].number_format = '"$"#,##0.00'
ws["A7"] = "Prices exclude tax; review monthly."
ws.merge_cells("A7:D7")
ws["A2"].comment = Comment("Check the renewal date.", "Olive Owner")
ws.conditional_formatting.add("D2:D4", CellIsRule(operator="greaterThan", formula=["20"], fill=PatternFill("solid", fgColor="F8CBAD")))
dv = DataValidation(type="whole", operator="between", formula1="0", formula2="100")
ws.add_data_validation(dv)
dv.add("B2:B4")
ws.freeze_panes = "A2"
ws.column_dimensions["A"].width = 18
wb.defined_names["GrandTotal"] = DefinedName("GrandTotal", attr_text="Budget!$D$5")
dates = wb.create_sheet("Dates")
dates.append(["Month", "Share"])
for month, share in [(date(2026, 1, 1), 0.25), (date(2026, 2, 1), 0.4), (date(2026, 3, 1), 0.35)]:
    dates.append([month, share])
for row in dates.iter_rows(min_row=2):
    row[0].number_format = "yyyy-mm-dd"
    row[1].number_format = "0%"
dates["D1"] = "=Budget!D5"
chart = BarChart()
chart.title = "Quantity"
chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=4), titles_from_data=True)
chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=4))
ws.add_chart(chart, "F2")
wb.save(out / "budget.xlsx")

# 9. A deck: title and bullet layouts, speaker notes, a table, a picture, a text box, a shape, a chart
picture = out / "_picture.png"
picture.write_bytes(png(240, 120))
prs = Presentation()
s = prs.slides.add_slide(prs.slide_layouts[0])
s.shapes.title.text = "Quarterly review"
s.placeholders[1].text = "Ledo pilot, November"
s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "Goals"
body = s.placeholders[1].text_frame
body.text = "Ship the pilot"
p = body.add_paragraph()
p.text = "Measure memory"
p.level = 1
p = body.add_paragraph()
p.text = "Write the report"
s.notes_slide.notes_text_frame.text = "Mention the memory numbers here."
s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = "Budget"
table = s.shapes.add_table(3, 3, Inches(1), Inches(2), Inches(6), Inches(1.5)).table
for r, row in enumerate([("Item", "Monthly", "Notes"), ("VPS-2", "$10", "4 vCore"), ("Backups", "$2", "B2")]):
    for c, v in enumerate(row):
        table.cell(r, c).text = v
s = prs.slides.add_slide(prs.slide_layouts[6])
s.shapes.add_picture(str(picture), Inches(1), Inches(1), width=Inches(3))
s.shapes.add_textbox(Inches(5), Inches(1), Inches(3), Inches(1)).text_frame.text = "A caption beside the picture."
s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(4), Inches(4), Inches(1)).text_frame.text = "Call to action"
s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = "Memory"
data = CategoryChartData()
data.categories = ["Idle", "Five documents"]
data.add_series("Collabora", (547, 771))
data.add_series("WordCraft", (103, 92))
s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.5), Inches(8), Inches(5), data)
prs.save(out / "deck.pptx")
picture.unlink()

print("\n".join(sorted(p.name for p in out.iterdir())))
