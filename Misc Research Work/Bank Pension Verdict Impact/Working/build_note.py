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
    "estimate based on the size of each bank's pension obligation.")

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
p = doc.add_paragraph("Split in proportion to standalone pension obligation at 31 March 2026 (FY26 annual reports; "
                      "Indian Bank estimated). PAT and adjusted book value include our estimates. Banks outside this "
                      "list are assumed to bear nothing.")
p.runs[0].font.size = Pt(8)
p.runs[0].italic = True

head("B. SBI not covered: mid case")
table(block(6 + 9 + 6, 8), W)

pdata = wb["Pension Data"]
ob = sum(pdata[f"B{r}"].value for r in range(5, 14))
ob_ex = ob - pdata["B5"].value
head("Who is more exposed")
doc.add_paragraph(
    "Central Bank of India shows the largest hit relative to profit and capital in both cases, followed by "
    "Punjab National Bank on profit. With SBI covered, Bank of Maharashtra, Canara Bank, Union Bank and Bank of "
    "Baroda are the least exposed on profit, at 13% to 20% of FY26 PAT. Without SBI, Punjab National Bank "
    "carries about a quarter of the total and Central Bank's hit reaches 89% of a year's profit.")
head("What the annual reports show")
doc.add_paragraph(
    f"The nine banks' pension obligations total about Rs {ob/100000:.2f} lakh crore, of which SBI is "
    f"{pdata['I5'].value:.0%}. The mid-case charge equals {62500/ob:.0%} of that total, or "
    f"{62500/ob_ex:.0%} of the other eight banks' obligations if SBI is left out. Most plans are close to fully "
    f"funded at March 2026. SBI is the exception, with a shortfall of Rs {pdata['G5'].value:,.0f} crore before "
    "any change to the pension formula.")
doc.add_paragraph(
    "An obligation-based split is better than one based on current staff cost, but it is still not the cost of "
    "the new formula. That depends on each bank's retiree numbers, grades and retirement dates.")

head("Open questions")
bullet("Coverage: ", "SBI, private banks that were in the Indian Banks' Association in 1993, and whether "
       "officers and workmen are treated alike.")
bullet("Recurrence: ", "whether pensions track later RBI revisions as well.")
bullet("Accounting and law: ", "any RBI amortisation, and any review petition.")
bullet("Still to do: ", "replace our estimate for Indian Bank with the figure from its FY26 annual report.")

p = doc.add_paragraph("Ruling details are from press reports; we have not checked the judgment text. "
                      "Estimates are for discussion and are not a recommendation.")
p.runs[0].font.size = Pt(8)
p.runs[0].italic = True

out = os.path.join(BASE, "PSU Banks Pension Ruling Note 14-12-2026 v2.docx")
doc.save(out)
print(out)
