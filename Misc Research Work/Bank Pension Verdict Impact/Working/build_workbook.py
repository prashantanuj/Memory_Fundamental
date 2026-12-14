"""Builds the PSU bank pension sensitivity workbook (new file; reads no other file)."""
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   "PSU Bank Pension Sensitivity v2.xlsx")

# Rs mn unless stated. PAT, adj. book, Tier 1, CMP, shares: valuation file.
# RWA and staff cost: individual bank models.
BANKS = [
    # name, PAT FY26, PAT FY27E, AdjBV FY26, Tier1 FY26, RWA FY26, staff FY26, CMP, shares mn
    ["State Bank of India"], ["Bank of Baroda"], ["Bank of India"], ["Bank of Maharashtra"],
    ["Canara Bank"], ["Central Bank of India"], ["Indian Bank"], ["Punjab National Bank"],
    ["Union Bank of India"],
]
RWA = [39621846, 10354337, 4968490, round(0.4907882766 * 4273627.346), 8286780,
       round(0.3958537555 * 5494795.666), round(0.4428810315 * 9879528.335), 9015471, 7611604]
STAFF = [657241, 157415, 103118, 33758, 192660, 75809, 107603, 187470, 152904]
MARKET = [  # PAT26, PAT27E, AdjBV26, Tier1, CMP, mcap (Rs cr)
    (80032, 87642, 467938, 0.1332578768, 1141, 1053214),
    (20021, 18347, 143532, 0.1364, 300.75, 155718),
    (10527, 12622, 75780, 0.1535561710, 179.1, 81552),
    (7019, 9338, 32724, 0.1541, 107.16, 82423),
    (19187, 15104, 101750, 0.1459, 136, 123361),
    (4369, 5721, 36805, 0.1561, 35.6, 32223),
    (12156, 13992, 70259, 0.1640, 928.35, 125045),
    (16904, 22094, 128677, 0.1515, 150.95, 173486),
    (18697, 21364, 118701, 0.1662679, 213.34, 162855),
]
N = len(BANKS)

NAVY = "1F3864"
HFILL = PatternFill("solid", fgColor=NAVY)
ZEBRA = PatternFill("solid", fgColor="EEF2F8")
INFILL = PatternFill("solid", fgColor="FFF2CC")
ESTFILL = PatternFill("solid", fgColor="FCE4D6")
HFONT = Font(name="Arial", size=9, bold=True, color="FFFFFF")
F = Font(name="Arial", size=9)
B = Font(name="Arial", size=9, bold=True)
BLUE = Font(name="Arial", size=9, color="0000FF")
TITLE = Font(name="Arial", size=12, bold=True, color=NAVY)
NOTE = Font(name="Arial", size=8, italic=True, color="595959")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
NUM = '#,##0;(#,##0);-'
PCT = '0.0%'


def put(ws, ref, v, font=F, fmt=None, fill=None, align=None):
    c = ws[ref]
    c.value = v
    c.font = font
    c.border = BOX
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if align:
        c.alignment = align
    return c


def header(ws, row, labels, col=1, height=42):
    for i, h in enumerate(labels):
        put(ws, f"{L(col+i)}{row}", h, HFONT, fill=HFILL,
            align=Alignment(horizontal="center", vertical="center", wrap_text=True))
    ws.row_dimensions[row].height = height


def widths(ws, w):
    for i, x in enumerate(w, 1):
        ws.column_dimensions[L(i)].width = x


def title(ws, t, sub):
    ws["A1"] = t
    ws["A1"].font = TITLE
    ws["A2"] = sub
    ws["A2"].font = NOTE
    ws.sheet_view.showGridLines = False


# Standalone pension plan at 31-Mar-26 and 31-Mar-25, Rs cr, from FY26 annual reports.
# name: (obligation FY26, assets FY26, obligation FY25, assets FY25, PDF page)
PENSION = {
    "State Bank of India": (209727.45, 167654.27, 204470.79, 167431.25, "272"),
    "Bank of Baroda": (33610.43, 31811.86, 32451.64, 29944.42, "306"),
    "Bank of India": (22624.96, 22055.73, 21915.55, 21388.63, "251"),
    "Bank of Maharashtra": (8290.25, 8205.91, 7992.57, 7988.21, "169, 211"),
    "Canara Bank": (31280.24, 30405.55, 30921.69, 28208.00, "504-505"),
    "Central Bank of India": (19314.30, 19165.26, 18318.01, 18171.85, "689"),
    "Punjab National Bank": (56815.00, 57870.86, 56210.33, 55515.39, "194-195"),
    "Union Bank of India": (34675.04, 34844.97, 33363.67, 33346.51, "634"),
    "Indian Bank": (23687.58, 23006.31, 21299.61, 20720.29, "447-449"),
}
PSHEET = "Pension Data"

wb = openpyxl.Workbook()

# ---------------- Inputs ----------------
inp = wb.active
inp.title = "Inputs"
title(inp, "Scenario inputs", "Yellow cells can be changed. All other tabs recalculate.")
header(inp, 4, ["Input", "Low", "Mid", "High"], height=20)
put(inp, "A5", "Total pre-tax liability for covered banks (Rs cr)")
for c, v in zip("BCD", [55000, None, 70000]):
    put(inp, f"{c}5", v if v else "=AVERAGE(B5,D5)", BLUE if v else F, NUM, INFILL if v else None)
rows = [(6, "Tax rate (relief on the charge)", 0.2517, '0.00%'),
        (7, "Amortisation period if permitted (years)", 5, '0'),
        (8, "Share borne by banks not in this file", 0.0, PCT),
        (9, "Annual pension outgo cited by pensioners (Rs cr)", 3524, NUM)]
for r, lab, v, fmt in rows:
    put(inp, f"A{r}", lab)
    put(inp, f"B{r}", v, BLUE, fmt, INFILL)
put(inp, "A11", "Allocation key in use: all nine banks", B)
put(inp, "B11", f"=IF(COUNT('Bank Data'!H5:H{4+N})={N},\"Pension obligation\",\"FY26 staff cost (proxy)\")", B)
put(inp, "A12", "Allocation key in use: excluding SBI", B)
put(inp, "B12", f"=IF(COUNT('Bank Data'!H6:H{4+N})={N-1},\"Pension obligation\",\"FY26 staff cost (proxy)\")", B)
inp["A14"] = ("Share borne by other banks is set to zero, so the nine banks carry the whole amount. "
              "That overstates each bank's share to the extent other covered banks pay part of it.")
inp["A14"].font = NOTE
widths(inp, [52, 22, 14, 14])

# ---------------- Bank Data ----------------
bd = wb.create_sheet("Bank Data")
title(bd, "Bank data, FY26 (Rs cr unless stated)",
      "Blue = typed from source. Black = formula.")
header(bd, 4, ["Bank", "PAT FY26A", "PAT FY27E (our est.)", "Adj. book value FY26A", "Tier 1 FY26A",
               "Risk-weighted assets FY26A", "Staff cost FY26A", "Pension obligation 31-Mar-26",
               "Pension plan assets 31-Mar-26", "CMP (Rs)", "Market cap"])
for i, (b, m) in enumerate(zip(BANKS, MARKET)):
    r = 5 + i
    put(bd, f"A{r}", b[0])
    for c, v, fmt in [("B", m[0], NUM), ("C", m[1], NUM), ("D", m[2], NUM), ("E", m[3], '0.00%'),
                      ("F", RWA[i] / 10, NUM), ("G", STAFF[i] / 10, NUM), ("J", m[4], '#,##0.0'),
                      ("K", m[5], NUM)]:
        put(bd, f"{c}{r}", v, BLUE, fmt)
    if b[0] in PENSION:
        put(bd, f"H{r}", f"='{PSHEET}'!B{r}", F, NUM)
        put(bd, f"I{r}", f"='{PSHEET}'!C{r}", F, NUM)
    else:  # Indian Bank: obligation estimated from the staff-cost ratio of the other nationalised banks
        others = [k for k in range(1, N) if BANKS[k][0] in PENSION]
        hs = ",".join(f"H{5+k}" for k in others)
        gs = ",".join(f"G{5+k}" for k in others)
        put(bd, f"H{r}", f"=G{r}*SUM({hs})/SUM({gs})", F, NUM, ESTFILL)
        put(bd, f"I{r}", "not available", F, None, ESTFILL)
t = 5 + N
put(bd, f"A{t}", "Total (nine banks)", B)
for c in "BCDFGHK":
    put(bd, f"{c}{t}", f"=SUM({c}5:{c}{t-1})", B, NUM)
bd.freeze_panes = "B5"
widths(bd, [24, 11, 12, 13, 10, 14, 11, 14, 14, 10, 12])


# ---------------- Sensitivity tabs ----------------
def sens(name, scen_col, label):
    ws = wb.create_sheet(name)
    title(ws, f"Bank-wise impact: {label} case (Rs cr)",
          "Estimates, not disclosures. Share of the total follows the allocation key shown on the Inputs tab.")
    cols = ["Bank", "Share of total", "Pre-tax charge", "After-tax charge", "% of FY26A PAT",
            "% of FY27E PAT", "% of adj. book", "Tier 1 hit (bps)", "Per share (Rs)",
            "% of market cap", "Yearly charge if amortised, % of FY27E PAT"]
    blocks = [(4, "A. SBI covered (all nine banks share the total)", 0),
              (4 + N + 6, "B. SBI not covered (the other eight share the same total)", 1)]
    for top, cap, skip in blocks:
        ws[f"A{top}"] = cap
        ws[f"A{top}"].font = B
        header(ws, top + 1, cols)
        first = top + 2
        last = first + N - skip - 1
        key_cell = "Inputs!$B$12" if skip else "Inputs!$B$11"
        src_first, src_last = 5 + skip, 4 + N
        for k in range(N - skip):
            r = first + k
            s = src_first + k
            kc = (f"IF({key_cell}=\"Pension obligation\",'Bank Data'!H{s}/SUM('Bank Data'!$H${src_first}:$H${src_last}),"
                  f"'Bank Data'!G{s}/SUM('Bank Data'!$G${src_first}:$G${src_last}))")
            z = ZEBRA if k % 2 else None
            vals = [("A", f"='Bank Data'!A{s}", None),
                    ("B", "=" + kc, PCT),
                    ("C", f"=B{r}*Inputs!${scen_col}$5*(1-Inputs!$B$8)", NUM),
                    ("D", f"=C{r}*(1-Inputs!$B$6)", NUM),
                    ("E", f"=D{r}/'Bank Data'!B{s}", PCT),
                    ("F", f"=D{r}/'Bank Data'!C{s}", PCT),
                    ("G", f"=D{r}/'Bank Data'!D{s}", PCT),
                    ("H", f"=D{r}/'Bank Data'!F{s}*10000", '0'),
                    ("I", f"=D{r}/('Bank Data'!K{s}/'Bank Data'!J{s})", '#,##0.0'),
                    ("J", f"=D{r}/'Bank Data'!K{s}", PCT),
                    ("K", f"=D{r}/Inputs!$B$7/'Bank Data'!C{s}", PCT)]
            for c, v, fmt in vals:
                put(ws, f"{c}{r}", v, F, fmt, z)
        tr = last + 1
        put(ws, f"A{tr}", "Total", B)
        for c, fmt in [("B", PCT), ("C", NUM), ("D", NUM)]:
            put(ws, f"{c}{tr}", f"=SUM({c}{first}:{c}{last})", B, fmt)
        rng = f"{src_first}:", src_last
        def tot(col):
            return f"SUM('Bank Data'!{col}{src_first}:{col}{src_last})"
        for c, v, fmt in [("E", f"=D{tr}/{tot('B')}", PCT), ("F", f"=D{tr}/{tot('C')}", PCT),
                          ("G", f"=D{tr}/{tot('D')}", PCT), ("H", f"=D{tr}/{tot('F')}*10000", '0'),
                          ("J", f"=D{tr}/{tot('K')}", PCT),
                          ("K", f"=D{tr}/Inputs!$B$7/{tot('C')}", PCT)]:
            put(ws, f"{c}{tr}", v, B, fmt)
        put(ws, f"I{tr}", None)
    ws.freeze_panes = "B4"
    widths(ws, [24, 10, 10, 10, 10, 10, 10, 10, 10, 10, 18])
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


sens("Mid Case", "C", "mid")
sens("Low Case", "B", "low")
sens("High Case", "D", "high")

# ---------------- Bank of Maharashtra disclosed data ----------------
m = wb.create_sheet("Maharashtra Pension")
title(m, "Bank of Maharashtra: pension plan as disclosed (Rs cr)",
      "Source: Annual Report FY26, AS-15 note, pages 169 and 211-212 of the PDF. Standalone.")
header(m, 4, ["Item", "FY26", "FY25"], height=20)
data = [(5, "Opening obligation", 7992.57, 7489.74), (6, "Interest cost", 553.45, 480.78),
        (7, "Current service cost", 252.12, 262.96), (8, "Past service cost", 0, 0),
        (9, "Benefits paid", -759.46, -797.27), (10, "Actuarial (gain) / loss", 251.57, 556.36),
        (11, "Closing obligation", "=SUM(B5:B10)", "=SUM(C5:C10)"),
        (13, "Opening plan assets", 7988.21, 7282.80), (14, "Expected return", 580.74, 493.77),
        (15, "Contributions", 349.72, 906.61), (16, "Benefits paid", -759.46, -797.27),
        (17, "Actuarial gain / (loss)", 46.70, 102.30),
        (18, "Closing plan assets", "=SUM(B13:B17)", "=SUM(C13:C17)"),
        (20, "Net liability on balance sheet", "=B11-B18", "=C11-C18"),
        (21, "Pension expense in staff cost", 429.70, 704.03)]
for r, lab, a, c_ in data:
    put(m, f"A{r}", lab, B if r in (11, 18, 20) else F)
    for c, v in (("B", a), ("C", c_)):
        put(m, f"{c}{r}", v, F if isinstance(v, str) else BLUE, '#,##0.00;(#,##0.00);-')
put(m, "A23", "Estimated pre-tax charge, mid case (SBI covered)")
put(m, "B23", "='Mid Case'!C9", F, NUM)
put(m, "A24", "Estimate as % of closing obligation")
put(m, "B24", "=B23/B11", F, PCT)
widths(m, [46, 13, 13])

# ---------------- Pension data and allocation comparison ----------------
pd_ = wb.create_sheet(PSHEET)
title(pd_, "Pension plan, standalone (Rs cr)", "FY26 annual reports, standalone.")
header(pd_, 4, ["Bank", "Obligation 31-Mar-26", "Plan assets 31-Mar-26", "Obligation 31-Mar-25",
                "Plan assets 31-Mar-25", "Funded ratio FY26", "Shortfall / (surplus) FY26",
                "Annual report page (PDF)", "Share by obligation", "Share by staff cost",
                "Mid-case charge as % of obligation"])
for i, b in enumerate(BANKS):
    r = 5 + i
    z = ZEBRA if i % 2 else None
    put(pd_, f"A{r}", b[0], F, None, z)
    d = PENSION.get(b[0])
    if d:
        for c, v in zip("BCDE", d[:4]):
            put(pd_, f"{c}{r}", v, BLUE, NUM, z)
        put(pd_, f"F{r}", f"=C{r}/B{r}", F, PCT, z)
        put(pd_, f"G{r}", f"=B{r}-C{r}", F, NUM, z)
        put(pd_, f"H{r}", d[4], F, None, z)
    else:
        put(pd_, f"B{r}", f"='Bank Data'!H{r}", F, NUM, ESTFILL)
        for c in "CDEFGH":
            put(pd_, f"{c}{r}", "n.a.", F, None, ESTFILL)
    put(pd_, f"I{r}", f"=B{r}/SUM($B$5:$B${4+N})", F, PCT, z)
    put(pd_, f"J{r}", f"='Bank Data'!G{r}/SUM('Bank Data'!$G$5:$G${4+N})", F, PCT, z)
    put(pd_, f"K{r}", f"='Mid Case'!C{6+i}/B{r}", F, PCT, z)
t = 5 + N
put(pd_, f"A{t}", "Total (nine banks)", B)
for c, fmt in [("B", NUM), ("I", PCT), ("J", PCT)]:
    put(pd_, f"{c}{t}", f"=SUM({c}5:{c}{t-1})", B, fmt)
put(pd_, f"K{t}", f"=Inputs!C5/B{t}", B, PCT)
pd_.freeze_panes = "B5"
widths(pd_, [24, 13, 13, 13, 13, 11, 13, 13, 11, 11, 15])

# ---------------- Notes ----------------
n = wb.create_sheet("Notes")
title(n, "Method, limits and open items", "")
lines = [
    ("Background", "Supreme Court judgment of 11-Dec-2026 (M.C. Singla): pension updation on the lines of the RBI scheme, arrears from 1-Mar-2019, three months to implement. Taken from press reports; the judgment text has not been checked."),
    ("Total liability", "Rs 55,000-70,000 cr is a published illustrative figure, not an actuarial valuation and not from the Court or the banks."),
    ("Pensioners' figure", "Rs 3,524 cr a year is the pensioners' own submission, which the Court did not adopt."),
    ("Allocation", "The total is split in proportion to each bank's standalone pension obligation at 31-Mar-26. This is closer than staff cost but still not the cost of the new formula, which depends on each bank's retiree numbers, grades and retirement dates."),
    ("SBI", "The judgment does not name SBI, and SBI's pension rules are separate. Both cases are shown."),
    ("Coverage", "Indian Overseas Bank, UCO Bank, Punjab & Sind Bank and any covered private banks are not in this file."),
    ("Tier 1", "Hit = after-tax charge / risk-weighted assets. Ignores any deferred tax asset deduction and mitigation."),
    ("Timing", "No RBI permission to spread the cost has been announced for this ruling. The amortised column is illustrative."),
    ("Needed next", "Each bank's own estimate of the impact."),
]
for i, (k, v) in enumerate(lines):
    r = 3 + i
    put(n, f"A{r}", k, B, align=Alignment(vertical="top"))
    put(n, f"B{r}", v, align=Alignment(wrap_text=True, vertical="top"))
    n.row_dimensions[r].height = 30
widths(n, [18, 110])

# ---------------- Key ratios: before and after ----------------
# FY27E RoA, RoE, adj. BVPS and adj. book (Rs cr): valuation file.
# CRAR, CET1 and risk-weighted assets at 30-Sep-26: Q2FY27 presentations and results.
# name order as BANKS: (RoA, RoE, BVPS, adj book, CRAR, CET1, RWA)
RATIOS = [
    (0.010843, 0.149056, 599.55, 553418, 0.1609, 0.1334, 4108751),
    (0.00858, 0.114631, 305.47, 158165, 0.1661, 0.142, 1025479),
    (0.010097, 0.133851, 196.94, 89673, 0.1778, 0.1549, 523230),
    (0.019801, 0.254434, 51.98, 39984, 0.18510000000000001, 0.1561, 226415),
    (0.007496, 0.127776, 124.46, 112892, 0.17190000000000003, 0.128, 882732),
    (0.009634, 0.138883, 47.42, 42918, 0.17679999999999998, 0.1597, 235233),
    (0.013261, 0.166558, 606.42, 81683, 0.16210000000000002, 0.1518, 485556),
    (0.010517, 0.145936, 126.97, 145930, 0.1795, 0.1444, 948163),
    (0.012839, 0.155979, 177.13, 135215, 0.1794, 0.1605, 798059),
]
kr = wb.create_sheet("Key Ratios", 1)
title(kr, "Impact on key ratios, mid case (full charge taken in FY27)",
      "RoA, RoE, book value: FY27 estimates. CRAR and CET1: reported at 30-Sep-26. All 'after' figures are our estimates.")
header(kr, 4, ["Bank", "RoA FY27E", "RoE FY27E", "Adj. book value per share (Rs)", "Adj. book value (Rs cr)",
               "CRAR Sep-26", "CET1 Sep-26", "Risk-weighted assets Sep-26 (Rs cr)"])
for i, b in enumerate(BANKS):
    r = 5 + i
    put(kr, f"A{r}", b[0])
    for c, v, fmt in zip("BCDEFGH", RATIOS[i], ['0.00%', '0.0%', '#,##0.0', NUM, '0.00%', '0.00%', NUM]):
        orange = c == "H" and b[0] in ("State Bank of India", "Bank of Baroda", "Central Bank of India")
        put(kr, f"{c}{r}", v, BLUE, fmt, ESTFILL if orange else None)
kr["A14"] = ("Orange risk-weighted assets are derived: SBI from the disclosed ratio to total assets, Bank of Baroda from "
             "capital and CRAR, Central Bank from September credit risk assets plus March market and operational risk assets.")
kr["A14"].font = NOTE

cols = ["Bank", "RoA before", "RoA after", "RoE before", "RoE after", "Book value per share before",
        "Book value per share after", "Book value fall", "CRAR before", "CRAR after", "CET1 before", "CET1 after"]
for top, cap, skip in [(16, "A. SBI covered", 0), (16 + N + 5, "B. SBI not covered", 1)]:
    kr[f"A{top}"] = cap
    kr[f"A{top}"].font = B
    header(kr, top + 1, cols)
    for k in range(N - skip):
        r = top + 2 + k
        d = 5 + skip + k                      # data row on this tab and Bank Data
        m = (6 if not skip else 6 + N + 6) + k  # matching row on Mid Case
        hit = f"'Mid Case'!D{m}"
        pat = f"'Bank Data'!C{d}"
        z = ZEBRA if k % 2 else None
        for c, v, fmt in [("A", f"=A{d}", None),
                          ("B", f"=B{d}", '0.00%'),
                          ("C", f"=B{d}*({pat}-{hit})/{pat}", '0.00%'),
                          ("D", f"=C{d}", '0.0%'),
                          ("E", f"=({pat}-{hit})/({pat}/C{d}-{hit}/2)", '0.0%'),
                          ("F", f"=D{d}", '#,##0.0'),
                          ("G", f"=D{d}-'Mid Case'!I{m}", '#,##0.0'),
                          ("H", f"=G{r}/F{r}-1", PCT),
                          ("I", f"=F{d}", '0.00%'),
                          ("J", f"=F{d}-{hit}/H{d}", '0.00%'),
                          ("K", f"=G{d}", '0.00%'),
                          ("L", f"=G{d}-{hit}/H{d}", '0.00%')]:
            put(kr, f"{c}{r}", v, F, fmt, z)
    # combined row
    r = top + 2 + N - skip
    a, z_ = 5 + skip, 4 + N
    pat = f"SUM('Bank Data'!C{a}:C{z_})"
    hit = f"SUM('Mid Case'!D{(6 if not skip else 6+N+6)}:D{(6 if not skip else 6+N+6)+N-skip-1})"
    assets = f"SUMPRODUCT('Bank Data'!C{a}:C{z_}/B{a}:B{z_})"
    equity = f"SUMPRODUCT('Bank Data'!C{a}:C{z_}/C{a}:C{z_})"
    rwa = f"SUM(H{a}:H{z_})"
    for c, v, fmt in [("A", "Combined", None),
                      ("B", f"={pat}/{assets}", '0.00%'), ("C", f"=({pat}-{hit})/{assets}", '0.00%'),
                      ("D", f"={pat}/{equity}", '0.0%'), ("E", f"=({pat}-{hit})/({equity}-{hit}/2)", '0.0%'),
                      ("F", None, None), ("G", None, None), ("H", f"=-{hit}/SUM(E{a}:E{z_})", PCT),
                      ("I", f"=SUMPRODUCT(F{a}:F{z_},H{a}:H{z_})/{rwa}", '0.00%'),
                      ("J", f"=I{r}-{hit}/{rwa}", '0.00%'),
                      ("K", f"=SUMPRODUCT(G{a}:G{z_},H{a}:H{z_})/{rwa}", '0.00%'),
                      ("L", f"=K{r}-{hit}/{rwa}", '0.00%')]:
        put(kr, f"{c}{r}", v, B, fmt)
kr.freeze_panes = "B5"
widths(kr, [24, 10, 10, 11, 12, 11, 11, 13, 10, 10, 10, 10])
kr.page_setup.orientation = "landscape"
kr.sheet_properties.pageSetUpPr.fitToPage = True
kr.page_setup.fitToHeight = 0

wb.save(OUT)
print(OUT)
