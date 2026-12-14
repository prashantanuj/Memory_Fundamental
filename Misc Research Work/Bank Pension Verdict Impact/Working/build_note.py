"""Builds the short Word note from the recalculated workbook."""
import os
import openpyxl
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt, Cm, RGBColor

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
wb = openpyxl.load_workbook(os.path.join(BASE, "PSU Bank Pension Sensitivity.xlsx"), data_only=True)
mid = wb["Mid Case"]
NAVY = RGBColor(0x1F, 0x38, 0x64)

doc = Document()
s = doc.sections[0]
s.page_height, s.page_width = Cm(29.7), Cm(21)
s.left_margin = s.right_margin = Cm(1.8)
s.top_margin = s.bottom_margin = Cm(1.5)
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(10.5)
st.paragraph_format.space_after = Pt(5)


def head(text, size=12):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(size)
    r.font.color.rgb = NAVY
    p.paragraph_format.keep_with_next = True
    return p


def bullet(lead, text):
    p = doc.add_paragraph(style="List Bullet")
    p.add_run(lead).bold = True
    p.add_run(text)
    p.paragraph_format.space_after = Pt(2)


def shade(cell, colour):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:fill"), colour)
    tcPr.append(sh)


def table(rows, widths):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = t.cell(i, j)
            c.width = Cm(widths[j])
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(v)
            r.font.size = Pt(9)
            if i == 0:
                r.bold = True
                r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                shade(c, "1F3864")
            elif i == len(rows) - 1:
                r.bold = True
                shade(c, "D9E1F2")
    hdr = t.rows[0]._tr.get_or_add_trPr()
    rep = OxmlElement("w:tblHeader")
    hdr.append(rep)


def block(first, count):
    """Rows: bank, pre-tax, % FY26 PAT, % FY27E PAT, % book, Tier 1 bps, amortised %."""
    out = [["Bank", "Pre-tax charge (Rs cr)", "% of FY26 PAT", "% of FY27E PAT",
            "% of adj. book", "Tier 1 hit (bps)", "5-year spread, % of FY27E PAT"]]
    for r in range(first, first + count + 1):  # banks plus total row
        v = lambda c: mid[f"{c}{r}"].value
        out.append([v("A"), f"{v('C'):,.0f}", f"{v('E'):.0%}", f"{v('F'):.0%}",
                    f"{v('G'):.1%}", f"{v('H'):.0f}", f"{v('K'):.1%}"])
    return out


W = [4.4, 2.4, 1.8, 1.8, 1.8, 1.7, 2.6]

p = head("PSU Banks: what the pension ruling could cost", 16)
d = doc.add_paragraph("14 December 2026")
d.runs[0].font.size = Pt(9)

doc.add_paragraph(
    "On 11 December 2026 the Supreme Court held that eligible retired bank employees are entitled to "
    "pension updation on the lines of the RBI scheme, with arrears from March 2019, to be implemented "
    "within three months. On our allocation, the charge is a heavy one-year hit to earnings and a "
    "manageable hit to capital. No bank has disclosed a figure, and the bank-wise split below is an "
    "estimate built on a proxy.")

head("Main points")
bullet("Size. ", "We use a published illustrative range of Rs 55,000-70,000 crore before tax, mid-point "
       "Rs 62,500 crore. It is not an actuarial valuation.")
bullet("Nine banks, mid case. ", "After tax the charge is about Rs 46,800 crore: 25% of FY26 profit, "
       "4.0% of adjusted book value and about 53 bps of Tier 1.")
bullet("SBI is the swing factor. ", "The judgment does not name it. If the same total falls on the other "
       "eight, the hit rises to 43% of FY26 profit, 6.6% of book and 96 bps.")
bullet("Spreading helps. ", "If RBI allowed five-year amortisation, as it did for family pension in 2021, "
       "the yearly charge would be 4.5% of FY27 estimated profit (7.9% without SBI). No such permission "
       "has been announced.")

head("A. SBI covered: mid case")
table(block(6, 9), W)
p = doc.add_paragraph("Split in proportion to FY26 staff cost. PAT and adjusted book value are our "
                      "estimates and reported figures. Banks outside this list are assumed to bear nothing.")
p.runs[0].font.size = Pt(8)
p.runs[0].italic = True

head("B. SBI not covered: mid case")
table(block(6 + 9 + 6, 8), W)

head("How to read the ranking")
doc.add_paragraph(
    "Central Bank of India shows the largest hit relative to profit and capital in both cases, and Bank of "
    "Maharashtra the smallest. Punjab National Bank, Canara Bank and Bank of India are also on the higher "
    "side of profit at risk. This ordering mostly reflects staff cost relative to profit. It does not yet "
    "reflect each bank's retiree base or pension funding, so it should not drive stock selection on its own.")
doc.add_paragraph(
    "Bank of Maharashtra is the one bank for which we have the disclosed plan: an obligation of Rs 8,290 "
    "crore against assets of Rs 8,206 crore at March 2026. Its estimated mid-case charge of Rs 1,265 crore "
    "equals 15% of that obligation. A well funded plan today does not cover a change in the pension formula.")

head("Open questions")
bullet("Coverage: ", "SBI, private banks that were in the Indian Banks' Association in 1993, and whether "
       "officers and workmen are treated alike.")
bullet("Recurrence: ", "whether pensions track later RBI revisions as well.")
bullet("Accounting and law: ", "any RBI amortisation, and any review petition.")
bullet("Our next step: ", "replace the staff-cost split with each bank's pension obligation from its FY26 "
       "annual report.")

p = doc.add_paragraph("Ruling details are from press reports; we have not checked the judgment text. "
                      "Estimates are for discussion and are not a recommendation.")
p.runs[0].font.size = Pt(8)
p.runs[0].italic = True

out = os.path.join(BASE, "PSU Banks Pension Ruling Note 14-12-2026.docx")
doc.save(out)
print(out)
