"""Rebuilds My Note.docx: the user's paragraph plus the key-ratio impact in plain language."""
import os
import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt, Cm, RGBColor

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = OUT = os.path.join(BASE, "My Note.docx")    # rebuilt in place
k = openpyxl.load_workbook(os.path.join(BASE, "PSU Bank Pension Sensitivity.xlsx"), data_only=True)["Key Ratios"]

NAVY = RGBColor(0x1F, 0x38, 0x64)
TITLE = "Bank pension ruling: impact on PSU banks"
paras = [p.text.strip() for p in Document(SRC).paragraphs if p.text.strip()]
# once built, the user's paragraph sits right under the title
own = (paras[1] if paras[0] == TITLE else " ".join(paras)).replace("Thisshould", "This should")

doc = Document()
s = doc.sections[0]
s.page_height, s.page_width = Cm(29.7), Cm(21)
s.left_margin = s.right_margin = Cm(1.6)
s.top_margin = s.bottom_margin = Cm(1.5)
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(10.5)
st.paragraph_format.space_after = Pt(5)


def head(text, new_page=False):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(12)
    r.font.color.rgb = NAVY
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.page_break_before = new_page


def bullet(lead, text):
    p = doc.add_paragraph(style="List Bullet")
    p.add_run(lead).bold = True
    p.add_run(text)
    p.paragraph_format.space_after = Pt(2)


def small(text):
    r = doc.add_paragraph().add_run(text)
    r.italic = True
    r.font.size = Pt(8)


def shade(cell, colour):
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:fill"), colour)
    cell._tc.get_or_add_tcPr().append(sh)


def table(first, count):
    """first = row of the first bank on Key Ratios; the Combined row follows the banks."""
    rows = [["Bank", "RoA %", "RoE %", "Book value per share (Rs)", "CRAR %", "CET1 %"]]
    for r in range(first, first + count + 1):
        v = lambda c: k[f"{c}{r}"].value
        arrow = lambda a, b, f: f"{f(v(a))} → {f(v(b))}"
        pct2 = lambda x: f"{x*100:.2f}"
        pct1 = lambda x: f"{x*100:.1f}"
        book = (arrow("F", "G", lambda x: f"{x:,.0f}") + f" ({v('H'):.0%})") if v("F") is not None else f"({v('H'):.0%})"
        rows.append([v("A"), arrow("B", "C", pct2), arrow("D", "E", pct1), book,
                     arrow("I", "J", pct1), arrow("K", "L", pct1)])
    widths = [3.9, 2.6, 2.6, 3.6, 2.5, 2.5]
    t = doc.add_table(rows=len(rows), cols=6)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        for j, text in enumerate(row):
            c = t.cell(i, j)
            c.width = Cm(widths[j])
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.keep_with_next = i < len(rows) - 1
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(text)
            run.font.size = Pt(9)
            if i == 0:
                run.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                shade(c, "1F3864")
            elif i == len(rows) - 1:
                run.bold = True
                shade(c, "D9E1F2")


# layout on the Key Ratios tab: section A banks from row 18, section B from row 32
A_FIRST, B_FIRST = 18, 16 + 9 + 5 + 2
a_tot = {c: k[f"{c}{A_FIRST + 9}"].value for c in "BCDEHIJKL"}
b_tot = {c: k[f"{c}{B_FIRST + 8}"].value for c in "BCDEHIJKL"}
assert k[f"A{A_FIRST + 9}"].value == k[f"A{B_FIRST + 8}"].value == "Combined"

p = doc.add_paragraph()
r = p.add_run(TITLE)
r.bold = True
r.font.size = Pt(16)
r.font.color.rgb = NAVY
doc.add_paragraph(own)

head("In one line")
doc.add_paragraph(
    "Banks would earn noticeably less in the year they take the charge, and their capital would dip a little "
    "but stay well above what the rules require.")

head("The impact in simple terms (nine PSU banks together)")
bullet("RoA (profit on every Rs 100 of assets): ",
       f"falls from Rs {a_tot['B']*100:.2f} to Rs {a_tot['C']*100:.2f}.")
bullet("RoE (profit on every Rs 100 of shareholders' money): ",
       f"falls from Rs {a_tot['D']*100:.1f} to Rs {a_tot['E']*100:.1f}.")
bullet("Book value (what each share is worth on the books): ", f"about {-a_tot['H']:.1%} lower.")
bullet("CRAR (total capital against risk-weighted assets): ",
       f"from {a_tot['I']:.1%} to {a_tot['J']:.1%}. The minimum is about 11.5%, higher for SBI.")
bullet("CET1 (the strongest layer of capital, mainly equity and reserves): ",
       f"from {a_tot['K']:.1%} to {a_tot['L']:.1%}. The minimum is about 8%, higher for SBI.")
doc.add_paragraph(
    f"If SBI is not covered and the other eight banks bear the same total, the fall is sharper: RoA "
    f"{b_tot['B']*100:.2f}% to {b_tot['C']*100:.2f}%, RoE {b_tot['D']*100:.1f}% to {b_tot['E']*100:.1f}%, "
    f"book value down {-b_tot['H']:.1%}, CRAR {b_tot['I']:.1%} to {b_tot['J']:.1%} and CET1 "
    f"{b_tot['K']:.1%} to {b_tot['L']:.1%}.")

head("A. Bank-wise, if SBI is covered (before → after)")
table(A_FIRST, 9)
small("Book value fall in brackets.")

head("B. Bank-wise, if SBI is not covered (before → after)")
table(B_FIRST, 8)
small("Book value fall in brackets.")

head("What this is based on")
bullet("Charge: ", "Rs 62,500 crore before tax for these banks, the mid-point of a published illustrative range "
       "of Rs 55,000-70,000 crore. It is not an official or actuarial figure.")
bullet("Split: ", "in proportion to each bank's pension obligation at 31 March 2026, from its annual report.")
bullet("Timing: ", "taken in full in FY27, after 25.17% tax relief. If banks are allowed to spread it over five "
       "years, the fall in RoA and RoE each year would be far smaller. No such permission has been announced.")
bullet("Starting figures: ", "RoA, RoE and book value are our FY27 estimates (book value is after net NPA). CRAR "
       "and CET1 are as reported at 30 September 2026; some risk-weighted assets are derived by us.")
small("Ruling details are from press reports; the judgment text has not been checked. Estimates are for "
      "discussion and are not a recommendation.")

doc.save(OUT)
print(OUT)
