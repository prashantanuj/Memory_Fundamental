"""Build the Social Worth Technologies (Fibe) IPO note. Forecast tables are read from the model workbook."""
import os
import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
MODEL = os.path.join(HERE, "..", "03 Model", "Social Worth Technologies - Financial Model.xlsx")
OUT = os.path.join(HERE, "Fibe (Social Worth Technologies) IPO Note 16-12-2026.docx")
NAVY = RGBColor(0x1F, 0x38, 0x64)
MCAP = 6800.4   # post-issue market cap at cap price, Rs crore
YEARS = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E"]

wb = openpyxl.load_workbook(MODEL, data_only=True)


def row(tab, label, nth=1):
    seen = 0
    for r in wb[tab].iter_rows():
        if r[0].value == label:
            seen += 1
            if seen == nth:
                return [c.value for c in r[1:7]]
    raise KeyError(f"{tab}: {label}")


def fmt(v, kind):
    if v is None or v == "":
        return "-"
    if kind == "n":
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    if kind == "d":
        return f"{v:,.2f}"
    if kind == "p":
        return f"{v * 100:.2f}%"
    if kind == "x":
        return f"{v:.2f}x"


doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Inches(8.5), Inches(11)
sec.left_margin = sec.right_margin = Inches(0.6)
sec.top_margin = sec.bottom_margin = Inches(0.4)
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
normal.font.size = Pt(9.5)
normal.paragraph_format.space_after = Pt(3)
normal.paragraph_format.space_before = Pt(0)
normal.paragraph_format.line_spacing = 1.0
WIDTH = 7.3


def shade(cell, fill):
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear")
    s.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(s)


def run(p, text, size=None, bold=False, color=None, italic=False):
    r = p.add_run(text)
    r.bold, r.italic = bold, italic
    if size:
        r.font.size = Pt(size)
    if color:
        r.font.color.rgb = color
    return r


def para(text="", size=None, bold=False, color=None, justify=True, after=3, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    if justify:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    prev = p._p.getprevious()
    if prev is not None and prev.tag == qn("w:tbl") and not italic:
        p.paragraph_format.space_before = Pt(4)
    if text:
        run(p, text, size, bold, color, italic)
    return p


def head(text):
    p = para(justify=False)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.keep_with_next = True
    run(p, text, 10, True, NAVY)
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    for k, v in (("val", "single"), ("sz", "6"), ("space", "2"), ("color", "1F3864")):
        b.set(qn("w:" + k), v)
    bdr.append(b)
    p._p.get_or_add_pPr().insert(1, bdr)


def bullet(lead, text):
    p = para()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    run(p, "•  ")
    run(p, lead + ": ", bold=True)
    run(p, text)


def widths(t, ws):
    t.autofit = False
    for g, w in zip(t._tbl.tblGrid, ws):
        g.set(qn("w:w"), str(int(w * 1440)))
    for r in t.rows:
        for c, w in zip(r.cells, ws):
            c.width = Inches(w)


def table(rows, first=None, size=8.5, title=None, left=False):
    n = len(rows[0])
    first = first or (WIDTH / n)
    ws = [first] + [(WIDTH - first) / (n - 1)] * (n - 1)
    if title:
        p = para(justify=False, after=1)
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_before = Pt(3)
        run(p, title, 9, True, NAVY)
    t = doc.add_table(rows=len(rows), cols=n)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, vals in enumerate(rows):
        trPr = t.rows[i]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if i == 0:
            trPr.append(OxmlElement("w:tblHeader"))
        for j, v in enumerate(vals):
            c = t.cell(i, j)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.keep_with_next = i < len(rows) - 1 and len(rows) <= 25
            if j and not left:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            run(p, str(v), size, i == 0, RGBColor(255, 255, 255) if i == 0 else None)
            if i == 0:
                shade(c, "1F3864")
    widths(t, ws)
    return t


def note(text):
    para(text, 8, after=2, italic=True)


