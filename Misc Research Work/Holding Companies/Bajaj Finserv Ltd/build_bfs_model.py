"""Build the Bajaj Finserv (BFS) holding-company working model (openpyxl, live formulas).
Same workflow as the CFHL holdco model: parent + investees + look-through bridge + SOTP.
Sources: BFS AR FY26 (standalone + consolidated + MD&A), BFS Q4FY26/Q1FY27/Q2FY27 BSE filings,
Bajaj Finance house model (values copied).
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

OUT = r"D:\AI Work\Misc Research Work\Holding Companies\Bajaj Finserv Ltd\Bajaj Finserv - Holdco Model.xlsx"
YEARS = ["FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E"]
COLS = "BCDEFG"
NAVY = "1F3864"
HDR = PatternFill("solid", fgColor=NAVY)
SEC = PatternFill("solid", fgColor="D9E2F3")
INP = PatternFill("solid", fgColor="FFF2CC")
BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
WHITE = Font(bold=True, color="FFFFFF")

wb = openpyxl.Workbook()


def sheet(name, title, widths=None):
    ws = wb.create_sheet(name)
    ws["A1"] = title
    ws["A1"].font = Font(bold=True, size=13, color=NAVY)
    ws.column_dimensions["A"].width = 58
    for c in "BCDEFGHIJ":
        ws.column_dimensions[c].width = 13
    if widths:
        for k, v in widths.items():
            ws.column_dimensions[k].width = v
    ws.sheet_view.showGridLines = False
    return ws


def yrhdr(ws, r, label=""):
    ws.cell(r, 1, label).font = WHITE
    ws.cell(r, 1).fill = HDR
    for i, y in enumerate(YEARS):
        c = ws.cell(r, 2 + i, y)
        c.font = WHITE
        c.fill = HDR
        c.alignment = Alignment(horizontal="center")


def sec(ws, r, text, ncol=7):
    for c in range(1, ncol + 1):
        ws.cell(r, c).fill = SEC
    ws.cell(r, 1, text).font = BOLD


def put(ws, r, label, vals, fmt="#,##0.00", inp_cols=(), bold=False, note=None, notecol=9):
    ws.cell(r, 1, label)
    if bold:
        ws.cell(r, 1).font = BOLD
    for i, v in enumerate(vals):
        if v is None:
            continue
        c = ws.cell(r, 2 + i, v)
        c.number_format = fmt
        if bold:
            c.font = BOLD
        if not (isinstance(v, str) and v.startswith("=")):
            c.font = Font(color="0000FF", bold=bold)
            if i in inp_cols:
                c.fill = INP
    if note:
        ws.cell(r, notecol, note).font = Font(italic=True, color="7F7F7F", size=9)


def f(template, cols=COLS, skip=0):
    out = []
    for i, c in enumerate(cols):
        if i < skip:
            out.append(None)
        else:
            p = cols[i - 1] if i > 0 else chr(ord(cols[0]) - 1)
            out.append(template.format(c=c, p=p))
    return out


# ------------------------------------------------------------------ Inputs
wi = wb.active
wi.title = "Inputs"
wi["A1"] = "BAJAJ FINSERV LTD (BFS) - HOLDING-COMPANY MODEL - INPUTS"
wi["A1"].font = Font(bold=True, size=13, color=NAVY)
wi.column_dimensions["A"].width = 64
wi.column_dimensions["B"].width = 16
wi.column_dimensions["C"].width = 100
wi.sheet_view.showGridLines = False
wi["A2"] = "Rs Crore unless stated. Blue = hardcoded input; yellow fill = judgement input to flex. Black = formula."
wi["A2"].font = Font(italic=True)
rows = [
    (4, "Bajaj Finance (BAJFINANCE) CMP, Rs", 1097.85, "#,##0.00", "NSE close of 26-Nov-2026 as held in the Bajaj Finance house model (Ratios!B3). Overwrite with a live quote.", True),
    (5, "Bajaj Finserv (BAJAJFINSV) CMP, Rs", 1865.00, "#,##0.00", "NSE close of 11-Dec-2026 (public quote page; 9-Dec 1,835). Dates differ from the Bajaj Finance price - refresh both on one day.", True),
    (6, "BFS equity shares, net of ESOP trust (Cr, FV Re 1)", 160.02, "#,##0.00", "Q2FY27 filing: paid-up capital Rs 160.02 Cr at FV Re 1. Mar-26: 159.87 Cr net of trust (160.05 Cr issued, AR26 Note 16).", False),
    (7, "BFS holding in Bajaj Finance (Cr shares, Re 1 FV)", 319.3661, "#,##0.0000", "AR26 standalone Note 32: 3,193,661,300 shares of Re 1 = 51.32% at Mar-26 (51.30% at Sep-26). Cost Rs 3,099.58 Cr.", False),
    (8, "Bajaj Finance promoter warrants - amount (Rs Cr)", 5800, "#,##0", "Q2FY27 note 5/6: BFS intends to subscribe to a preferential issue of warrants up to Rs 5,800 Cr (Board of Bajaj Finance, 1-Oct-2026).", False),
    (9, "Bajaj Finance promoter warrants - price (Rs per share)", 1010, "#,##0", "Per the Bajaj Finance house model (Capital Adequacy r43). Verify against the exchange filing.", True),
    (10, "Warrant shares on conversion (Cr)", "=B8/B9", "#,##0.0000", "Equals Rs 5,800 Cr / Rs 1,010. Converts in FY28E in the Bajaj Finance house model.", False),
    (11, "BFS holding in Bajaj General Insurance", 0.7733, "0.00%", "Q2FY27 note 1: 77.33% (74.00% until Jan-2026; 75.01% after buying 1.01% from Allianz; 77.33% after the 12-Mar-2026 buyback).", False),
    (12, "BFS holding in Bajaj Life Insurance", 0.7733, "0.00%", "Same as Bajaj General. The balance is held by promoter-group companies (100% Bajaj-owned after Allianz exit).", False),
    (13, "Bajaj Finance consolidated attributable PAT / standalone PAT (x)", 1.126, "0.000", "H1FY27: consolidated PAT 12,447 less BHFL minority ~196 = 12,251 over standalone 10,882 = 1.126x. FY26A core factor 1.143x.", True),
    (14, "Minority share of Bajaj Housing Finance inside Bajaj Finance", 0.133, "0.0%", "Bajaj Finance holds 86.70% of BHFL (Q2FY27 note 1).", False),
    (15, "Emerging businesses at BFS cost (Direct, Health, Asset Mgmt, Ventures, Alt, others) - Mar-26", "=B16-3099.58-515.59-616.95", "#,##0.00", "Cost of investments in subsidiaries less Bajaj Finance, Bajaj Life, Bajaj General (AR26 Note 6).", False),
    (16, "Investments in subsidiaries and JV at cost - Mar-26", 7261.33, "#,##0.00", "AR26 standalone balance sheet; Rs 7,641.34 Cr at Sep-26.", False),
    (18, "VALUATION - Bajaj Finance target P/ABV on FY28E ABV (x) - Base", 4.5, "0.00", "Applied to Mar-28E standalone ABV/sh. Bear 3.6x / Bull 5.2x on SOTP tab. CMP-implied on the same basis shown on SOTP.", True),
    (19, "VALUATION - Bajaj Life: multiple of FY27E VNB added to FY27E embedded value (x) - Base", 13.0, "0.0", "EV + multiple x VNB. Bear 9x / Bull 18x. Cross-checked to the Allianz exit price (SOTP section 5).", True),
    (20, "VALUATION - Bajaj General: P/B on FY27E net worth (x) - Base", 4.3, "0.00", "Net worth = Ind AS segment capital employed (after the 2026 distribution). Bear 3.0x / Bull 5.5x.", True),
    (21, "VALUATION - emerging businesses: multiple of BFS cost (x) - Base", 1.0, "0.00", "Loss-making (Q2FY27 loss Rs 144 Cr); held at cost. Bear 0.5x / Bull 1.5x.", True),
    (22, "VALUATION - holding-company discount to NAV - Base", 0.25, "0%", "Market-implied discount is on SOTP tab. Base assumes it narrows to 25%. BFS is a controlling operating holdco, not a pure investment holdco.", True),
    (24, "Parent: yield on liquid assets FY28E onward", 0.07, "0.0%", "FY26A interest Rs 190 Cr on ~Rs 2,160 Cr opening liquid assets = 8.8% (includes coupons on Bajaj Finance debentures). FY27E set on the Parent tab.", True),
    (25, "Parent: other income - rental, windpower, others (Rs Cr p.a., FY27E onward)", 120.0, "#,##0.00", "FY26A Rs 98 Cr (rental 5 + windpower 24 + other 60 + sale gains 8); H1FY27 Rs 75 Cr.", True),
    (26, "Parent: operating expenses FY27E (Rs Cr)", 500.0, "#,##0.00", "H1FY27 Rs 241 Cr (FY26A Rs 296 Cr) after Rs 800 Cr PPE addition and depreciation catch-up.", True),
    (27, "Parent: opex growth FY28E onward (% p.a.)", 0.08, "0.0%", "", True),
    (28, "Parent: effective tax rate", 0.22, "0.0%", "FY26A 19.6% (incl. prior-year credit), H1FY27 23.0%. Tax leaks because only part of dividend income is covered by the s.80M deduction.", True),
    (32, "Parent: cost of funding if liquid assets turn negative (% p.a.)", 0.08, "0.0%", "The Rs 5,800 Cr warrants plus capital for the emerging businesses can exhaust parent liquidity in FY28E; any shortfall is assumed funded at this rate (judgement).", True),
    (30, "Emerging businesses + Ind AS adjustments: H2FY27E contribution to attributable PAT (Rs Cr)", -400.0, "#,##0", "H1FY27 balancing item is on the Q2FY27 Actuals tab. Emerging-business losses were Rs 144 Cr in Q2FY27; the rest is Ind AS vs Indian GAAP at the insurers.", True),
    (31, "Emerging businesses + Ind AS adjustments: FY28E onward (Rs Cr p.a.)", -800.0, "#,##0", "FY26A balancing item was Rs -1,217 Cr; it includes unrealised MTM and emerging losses. Judgement.", True),
]
for r, lab, val, fm, note, j in rows:
    wi.cell(r, 1, lab)
    c = wi.cell(r, 2, val)
    c.number_format = fm
    if not isinstance(val, str):
        c.font = BLUE
        if j:
            c.fill = INP
    wi.cell(r, 3, note).font = Font(italic=True, color="595959", size=9)
wi["A3"] = "Market data and holdings"; wi["A3"].font = BOLD
wi["A17"] = "Valuation judgements"; wi["A17"].font = BOLD
wi["A23"] = "Parent drivers"; wi["A23"].font = BOLD
wi["A29"] = "Look-through bridge judgements"; wi["A29"].font = BOLD
wi["A34"] = ("Prices come from public quote pages and are NOT same-day; the BFS and Bajaj Finance prices are 15 days apart. "
             "Refresh B4/B5 together before using the discount outputs.")
wi["A34"].font = Font(italic=True, color="C00000")

# ------------------------------------------------------------------ Bajaj Finance
wc = sheet("Bajaj Finance", "INVESTEE 1 - BAJAJ FINANCE LTD (BFL, listed, 51.3% BFS) - values from the Bajaj Finance house model (Nov-2026 re-base)", {"I": 80})
yrhdr(wc, 3, "Rs Crore unless stated")
put(wc, 4, "PAT - standalone", [16661.50, 17803.87, 22813.57, 28633.52, 35146.90, 42232.85],
    note="House model Executive Summary r22. FY25A/FY26A include BHFL share-sale gains of Rs 2,544 / 1,166 Cr (net).")
put(wc, 5, "Net worth (standalone)", [87995.71, 103122.34, 135892.01, 164580.51, 194455.37, 229930.97], note="House model BS. FY27E-28E include the Rs 17,500 Cr raise (QIP 11,700 + warrants 5,800).")
put(wc, 6, "Period-end shares (Cr, Re 1 FV)", [618.64, 621.79, 633.20, 638.95, 638.95, 638.95], note="House model Capital Adequacy r53. FY25A = weighted average used for BVPS in the house model.")
put(wc, 7, "Dividend per share declared for the year (Rs)", [5.62, 6.00, 5.04, 6.72, 8.25, 10.58], note="FY26A Rs 6.00 includes Rs 0.60 special. Paid in the following year.")
put(wc, 8, "EPS (Rs)", [26.93, 28.65, 36.46, 45.04, 55.04, 66.14])
put(wc, 9, "Adjusted book value per share (Rs)", [139.52, 162.93, 210.81, 253.09, 299.08, 353.65], note="(Net worth - net Stage 3) / shares, standalone.")
put(wc, 10, "Standalone AUM", [308832, 372986, 469616.76, 581910.06, 709359.33, 850480.83], fmt="#,##0")
put(wc, 11, "Book value per share (Rs)", f("={c}5/{c}6"))
put(wc, 12, "ROE on average net worth (%)", [None] + f("={c}4/AVERAGE({p}5,{c}5)", skip=1)[1:], fmt="0.0%")
put(wc, 13, "PAT - consolidated, attributable to owners of Bajaj Finance", [16638, 19017, "=D4*D14", "=E4*E14", "=F4*F14", "=G4*G14"],
    note="FY25A/FY26A: BFS Q4FY26 filing Annexure B (FY26 Rs 19,332 Cr total incl. BHFL minority Rs 315 Cr). FY27E+ = standalone x factor.")
put(wc, 14, "Consolidated attributable / standalone PAT (x)", ["=B13/B4", "=C13/C4"] + ["=Inputs!$B$13"] * 4, fmt="0.000",
    note="FY25A/FY26A ratios are depressed by the one-off gains sitting in standalone PAT; FY26A core (ex gains) is 1.143x.")
sec(wc, 15, "BFS's stake")
put(wc, 16, "BFS shares held (Cr, period-end)", [319.3661, 319.3661, "=Inputs!$B$7", "=Inputs!$B$7+Inputs!$B$10", "=Inputs!$B$7+Inputs!$B$10", "=Inputs!$B$7+Inputs!$B$10"],
    fmt="#,##0.0000", note="Warrant shares assumed to convert in FY28E (house model).")
put(wc, 17, "BFS stake in Bajaj Finance (%)", [0.5139, 0.5132, "=D16/D6", "=E16/E6", "=F16/F6", "=G16/G6"], fmt="0.00%",
    note="FY25A/FY26A as reported (AR26 Note 32). Falls to ~50.4% after the Rs 11,700 Cr QIP (BFS not a QIP buyer) and recovers to ~50.9% when the warrants convert.")
put(wc, 18, "Dividend received by BFS (paid on prior-year DPS)", [1144.14, 1788.45, "=C7*C16", "=D7*D16", "=E7*E16", "=F7*F16"],
    note="FY25A/FY26A: AR26 Note 32. FY27E = Rs 6.00 x 319.37 Cr = Rs 1,916 Cr, which ties the Q2FY27 standalone dividend income of Rs 1,916.19 Cr.")
put(wc, 19, "BFS share of Bajaj Finance attributable PAT", f("={c}17*{c}13"))
put(wc, 20, "BFS share of Bajaj Finance standalone net worth", f("={c}17*{c}5"))
put(wc, 21, "Dividend as % of BFS share of PAT (Bajaj Finance payout to BFS)", f("={c}18/{c}19"), fmt="0.0%")
wc["A23"] = ("Why this matters: Bajaj Finance keeps ~85% of earnings, but the Rs 6 per share it paid for FY26 still sends Rs 1,916 Cr to BFS - far more than the Rs 75 Cr that Cholamandalam "
             "sends its holding company. The dividend cover is why BFS can fund the Rs 5,800 Cr warrants and the insurance buy-out from accruals.")
wc["A23"].alignment = Alignment(wrap_text=True, vertical="top")
wc.merge_cells("A23:G25")

# ------------------------------------------------------------------ Bajaj General
wg = sheet("Bajaj General", "INVESTEE 2 - BAJAJ GENERAL INSURANCE LTD (formerly Bajaj Allianz General; 77.33% BFS) - Indian GAAP P&L, Ind AS capital employed", {"I": 90})
yrhdr(wg, 3, "Rs Crore unless stated")
put(wg, 4, "Gross written premium", [21583, 23326, "=F27", "=D4*(1+E5)", "=E4*(1+F5)", "=F4*(1+G5)"], fmt="#,##0", note="BFS Q4FY26 Annexure D. FY27E = H1 actual + H2 estimate (rows 27-35).")
put(wg, 5, "GWP growth (%)", [None, "=C4/B4-1", "=D4/C4-1", 0.10, 0.11, 0.11], fmt="0.0%", inp_cols=(3, 4, 5), note="Tender-driven crop and government health premia are volatile; ex-tender growth was 21% in Q2FY27.")
put(wg, 6, "Net earned premium", [9565, 9519, "=F29", "=D6*(1+E9)", "=E6*(1+F9)", "=F6*(1+G9)"], fmt="#,##0")
put(wg, 7, "Underwriting result", [-77, -441, "=F31"] + f("={c}6*(1-{c}8)", cols="EFG"), fmt="#,##0", note="Negative = underwriting loss; the business earns through float.")
put(wg, 8, "Combined ratio, implied on net earned premium (%)", ["=1-B7/B6", "=1-C7/C6", "=1-D7/D6", 1.040, 1.035, 1.030], fmt="0.0%", inp_cols=(3, 4, 5),
    note="Implied ratio runs above the disclosed IRDAI ratio (FY26A 102.8%, H1FY27 104.7%) because the disclosed one uses net written premium for expenses.")
put(wg, 9, "NEP growth (%)", [None, "=C6/B6-1", "=D6/C6-1", 0.14, 0.13, 0.12], fmt="0.0%", inp_cols=(3, 4, 5), note="NEP +23% in Q2FY27 as retention rose.")
put(wg, 10, "Investment and other income (net)", [2522, 3019, "=F32", "=D10*(1+E11)", "=E10*(1+F11)", "=F10*(1+G11)"], fmt="#,##0")
put(wg, 11, "Investment income growth (%)", [None, "=C10/B10-1", "=D10/C10-1", 0.07, 0.10, 0.10], fmt="0.0%", inp_cols=(3, 4, 5), note="Float shrank after the 2026 distribution to shareholders (Rs 3,515 Cr per the Q2FY27 release).")
put(wg, 12, "Profit before tax", f("={c}7+{c}10"), fmt="#,##0", bold=True, note="FY25A 2,445 / FY26A 2,578 tie Annexure D.")
put(wg, 13, "Tax", [613, 636, "=D12-F34"] + f("={c}12*{c}14", cols="EFG"), fmt="#,##0")
put(wg, 14, "Tax rate (%)", ["=B13/B12", "=C13/C12", "=D13/D12", 0.25, 0.25, 0.25], fmt="0.0%", inp_cols=(3, 4, 5))
put(wg, 15, "PAT (Indian GAAP)", f("={c}12-{c}13"), fmt="#,##0", bold=True, note="FY25A 1,832 / FY26A 1,942 tie Annexure D.")
put(wg, 16, "Net worth (Ind AS segment capital employed, closing)", [12152.02, 10445.07, "=D35+E34", "=D16+E15-E18", "=E16+F15-F18", "=F16+G15-G18"], fmt="#,##0",
    note="Segment capital employed (BFS filings): Rs 10,445 Cr Mar-26, Rs 9,143 Cr Sep-26 after the distribution. FY27E = Sep-26 + H2E PAT.")
put(wg, 17, "ROE on average net worth (%)", [None] + f("={c}15/AVERAGE({p}16,{c}16)", skip=1)[1:], fmt="0.0%")
put(wg, 18, "Dividend / distribution paid by Bajaj General (100%)", [661.43, 0, 1925, "=E19*D15", "=F19*E15", "=G19*F15"], fmt="#,##0",
    note="FY25A = Rs 489.41 Cr to BFS at 74%. FY27E: Q1FY27 Rs 1,925 Cr (Rs 1,488.27 Cr to BFS at 77.33%, Q1FY27 filing). Later years = payout of prior-year PAT.")
put(wg, 19, "Payout of prior-year PAT (%)", [None, None, "=D18/C15", 0.60, 0.60, 0.60], fmt="0%", inp_cols=(3, 4, 5))
put(wg, 20, "BFS holding (%)", [0.74, 0.745, "=Inputs!$B$11", "=Inputs!$B$11", "=Inputs!$B$11", "=Inputs!$B$11"], fmt="0.00%", note="FY26A is a time-weighted blend (74% to 8-Jan, 75.01% to 12-Mar, 77.33% after).")
put(wg, 21, "Dividend received by BFS", [489.41, 0, 1488.27, "=E18*E20", "=F18*F20", "=G18*G20"], fmt="#,##0.00")
put(wg, 22, "BFS share of PAT", f("={c}15*{c}20"), fmt="#,##0")
put(wg, 23, "BFS share of net worth", f("={c}16*{c}20"), fmt="#,##0")
sec(wg, 25, "FY27E build: H1 actual (Q2FY27 filing, 3-Nov-2026) + H2 estimate", 7)
for i, h in enumerate(["", "H1FY26A", "H2FY26A", "H1FY27A", "H2FY27E", "FY27E"]):
    c = wg.cell(26, 1 + i, h); c.font = WHITE; c.fill = HDR; c.alignment = Alignment(horizontal="center")
put(wg, 27, "Gross written premium", [11615, "=C4-B27", 12845, "=C27*(1+E28)", "=D27+E27"], fmt="#,##0", note="H1FY27 Rs 12,845 Cr (+10.6%).")
wg.cell(28, 1, "H2FY27E GWP growth (judgement)")
c = wg.cell(28, 5, 0.09); c.number_format = "0.0%"; c.font = BLUE; c.fill = INP
put(wg, 29, "Net earned premium", [4632, "=C6-B29", 5616, "=C29*(1+E30)", "=D29+E29"], fmt="#,##0")
wg.cell(30, 1, "H2FY27E NEP growth (judgement)")
c = wg.cell(30, 5, 0.20); c.number_format = "0.0%"; c.font = BLUE; c.fill = INP
put(wg, 31, "Underwriting result", [-208, "=C7-B31", -246, -250, "=D31+E31"], fmt="#,##0", inp_cols=(3,), note="H2E: Q2FY27 loss Rs 115 Cr incl. NATCAT Rs 75 Cr; H2 assumed at the H1 run-rate.")
put(wg, 32, "Investment and other income", [1791, "=C10-B32", 1445, 1400, "=D32+E32"], fmt="#,##0", inp_cols=(3,))
put(wg, 33, "Profit before tax", f("={c}31+{c}32", cols="BCDEF"), fmt="#,##0", bold=True)
put(wg, 34, "PAT", [1177, "=C15-B34", 898, "=E33*(1-0.25)", "=D34+E34"], fmt="#,##0", note="H1FY27 PAT Rs 898 Cr (Q1 478, Q2 420) vs Rs 1,177 Cr.")
put(wg, 35, "Capital employed (Ind AS segment)", [None, 10445.07, 9143.00, None, None], fmt="#,##0.00", note="Mar-26 and Sep-26.")
wg["A37"] = ("Memo: solvency 229% at Sep-26 against a 150% minimum (Q2FY27 release). Indian GAAP numbers are used for earnings; the Ind AS difference sits in the "
             "balancing item on the Look-through tab. Underwriting is loss-making by design: float income carries the profit.")
wg["A37"].alignment = Alignment(wrap_text=True, vertical="top")
wg.merge_cells("A37:G39")

# ------------------------------------------------------------------ Bajaj Life
wl_ = sheet("Bajaj Life", "INVESTEE 3 - BAJAJ LIFE INSURANCE LTD (formerly Bajaj Allianz Life; 77.33% BFS) - Indian GAAP, embedded value basis", {"I": 90})
yrhdr(wl_, 3, "Rs Crore unless stated")
put(wl_, 4, "Gross written premium", [27160, 32896, "=F27", "=D4*(1+E5)", "=E4*(1+F5)", "=F4*(1+G5)"], fmt="#,##0", note="BFS Annexure E; AR26 MD&A p.55.")
put(wl_, 5, "GWP growth (%)", [None, "=C4/B4-1", "=D4/C4-1", 0.14, 0.13, 0.12], fmt="0.0%", inp_cols=(3, 4, 5))
put(wl_, 6, "Value of new business (VNB)", [1152, 1626, "=F29", "=D6*(1+E7)", "=E6*(1+F7)", "=F6*(1+G7)"], fmt="#,##0", note="FY26A NBM 19.2% (14.5% FY25A). H1FY27 VNB Rs 783 Cr (+53%).")
put(wl_, 7, "VNB growth (%)", [None, "=C6/B6-1", "=D6/C6-1", 0.22, 0.18, 0.16], fmt="0.0%", inp_cols=(3, 4, 5))
put(wl_, 8, "PAT (Indian GAAP)", [508, 226, "=F31", 520, 700, 900], fmt="#,##0", inp_cols=(3, 4, 5), note="FY26A PAT hit by GST exemption on life premia and new labour codes (Rs 270 Cr before the code charge).")
put(wl_, 9, "Embedded value (closing)", [23805, 25299, "=C9*(1+D10)", "=D9*(1+E10)", "=E9*(1+F10)", "=F9*(1+G10)"], fmt="#,##0", note="AR26 MD&A p.55: Rs 25,299 Cr Mar-26 (Rs 23,805 Cr Mar-25). No dividend paid by Bajaj Life.")
put(wl_, 10, "Return on embedded value (%)", [None, "=C9/B9-1", 0.145, 0.14, 0.14, 0.14], fmt="0.0%", inp_cols=(2, 3, 4, 5), note="FY26A 6.3% reported growth in EV (after distributions to Allianz-related buyback); operating ROEV guided mid-teens. Judgement.")
put(wl_, 11, "Net worth (Ind AS segment capital employed, closing)", [8907.86, 3100.24, "=D35+E31", "=D11+E8", "=E11+F8", "=F11+G8"], fmt="#,##0",
    note="Falls sharply in FY26 (Ind AS reserve and the 3% buyback of Allianz's stake). Rs 2,364 Cr at Sep-26.")
put(wl_, 12, "BFS holding (%)", [0.74, 0.745, "=Inputs!$B$12", "=Inputs!$B$12", "=Inputs!$B$12", "=Inputs!$B$12"], fmt="0.00%")
put(wl_, 13, "BFS share of PAT", f("={c}8*{c}12"), fmt="#,##0")
put(wl_, 14, "BFS share of Ind AS net worth", f("={c}11*{c}12"), fmt="#,##0")
put(wl_, 15, "BFS share of embedded value", f("={c}9*{c}12"), fmt="#,##0")
put(wl_, 16, "Dividend received by BFS", [368.03, 0, 0, 0, 0, 0], fmt="#,##0.00", note="FY25A Rs 368.03 Cr (AR26 Note 32). Nil since: capital is retained for growth and solvency (255% Sep-26).")
sec(wl_, 25, "FY27E build: H1 actual (Q2FY27 filing, 3-Nov-2026) + H2 estimate", 7)
for i, h in enumerate(["", "H1FY26A", "H2FY26A", "H1FY27A", "H2FY27E", "FY27E"]):
    c = wl_.cell(26, 1 + i, h); c.font = WHITE; c.fill = HDR; c.alignment = Alignment(horizontal="center")
put(wl_, 27, "Gross written premium", [13844, "=C4-B27", 17675, "=C27*(1+E28)", "=D27+E27"], fmt="#,##0", note="H1FY27 Rs 17,675 Cr (+28%).")
wl_.cell(28, 1, "H2FY27E GWP growth (judgement)")
c = wl_.cell(28, 5, 0.15); c.number_format = "0.0%"; c.font = BLUE; c.fill = INP
put(wl_, 29, "Value of new business", [512, "=C6-B29", 783, "=C29*(1+E30)", "=D29+E29"], fmt="#,##0", note="Q1FY27 271, Q2FY27 512.")
wl_.cell(30, 1, "H2FY27E VNB growth (judgement)")
c = wl_.cell(30, 5, 0.30); c.number_format = "0.0%"; c.font = BLUE; c.fill = INP
put(wl_, 31, "PAT (Indian GAAP)", [184, "=C8-B31", 106, 250, "=D31+E31"], fmt="#,##0", inp_cols=(3,), note="H1FY27 PAT Rs 106 Cr (Q1 51, Q2 55). H2E Rs 250 Cr judgement.")
put(wl_, 35, "Capital employed (Ind AS segment)", [None, 3100.24, 2364.15, None, None], fmt="#,##0.00", note="Mar-26 and Sep-26.")
wl_["A37"] = ("Memo: solvency 255% at Sep-26 (266% Mar-26) against a 150% minimum. Life insurers' Ind AS profits swing with equity markets (segment PBT Q4FY26 -138, Q1FY27 +460, Q2FY27 +437), "
              "which is why valuation rests on embedded value and VNB and not on the Ind AS profit.")
wl_["A37"].alignment = Alignment(wrap_text=True, vertical="top")
wl_.merge_cells("A37:G39")

# ------------------------------------------------------------------ Parent
wp = sheet("Parent", "BFS STANDALONE (PARENT-ONLY) - unregistered CIC - income, cash and balance sheet", {"I": 90})
yrhdr(wp, 3, "Rs Crore unless stated")
sec(wp, 4, "Profit & loss")
put(wp, 5, "Dividend income - Bajaj Finance", f("='Bajaj Finance'!{c}18"), note="FY25A 1,144.14 / FY26A 1,788.45 (AR26 Note 32).")
put(wp, 6, "Dividend income - Bajaj General", f("='Bajaj General'!{c}21"))
put(wp, 7, "Dividend income - Bajaj Life", f("='Bajaj Life'!{c}16"), note="FY25A components sum to Rs 2,001.58 Cr, the reported dividend income.")
put(wp, 8, "Net interest (income on liquid assets less funding cost of any shortfall)", [226.02, 190.42, "=MAX(C29,0)*D24+MIN(C29,0)*Inputs!$B$32", "=MAX(D29,0)*E24+MIN(D29,0)*Inputs!$B$32", "=MAX(E29,0)*F24+MIN(E29,0)*Inputs!$B$32", "=MAX(F29,0)*G24+MIN(F29,0)*Inputs!$B$32"], note="Yield on opening liquid assets (row 24). H1FY27 actual Rs 109.55 Cr.")
put(wp, 9, "Other income (rental, windpower, others)", [71.59, 97.95] + ["=Inputs!$B$25"] * 4, note="Residual of reported total income (FY25A Rs 2,299.19 Cr, FY26A Rs 2,076.82 Cr).")
put(wp, 10, "Total income", f("=SUM({c}5:{c}9)"), bold=True, note="FY25A 2,299.19 / FY26A 2,076.82 tie the Q4FY26 filing.")
put(wp, 11, "Operating expenses", [249.79, 295.75, "=Inputs!$B$26", "=D11*(1+Inputs!$B$27)", "=E11*(1+Inputs!$B$27)", "=F11*(1+Inputs!$B$27)"])
put(wp, 12, "Profit before tax", f("={c}10-{c}11"), bold=True)
put(wp, 13, "Tax", [490.53, 349.34] + f("={c}12*Inputs!$B$28", cols="DEFG"))
put(wp, 14, "PAT", f("={c}12-{c}13"), bold=True, note="FY25A 1,558.87 / FY26A 1,431.73 tie the Q4FY26 filing. H1FY27 actual Rs 2,576.13 Cr.")
put(wp, 15, "EPS (Rs, on period shares)", f("={c}14/Inputs!$B$6"), note="FY26A Rs 8.96 reported.")
put(wp, 16, "Parent PAT excluding subsidiary dividends (contribution to consolidation)", f("={c}14-({c}5+{c}6+{c}7)"))
put(wp, 17, "Dividends from subsidiaries as % of parent total income", f("=({c}5+{c}6+{c}7)/{c}10"), fmt="0.0%")
sec(wp, 19, "Dividend policy")
put(wp, 20, "BFS DPS declared for the year (Rs, FV Re 1)", [1.0, 1.5, 1.75, 2.0, 2.25, 2.5], inp_cols=(2, 3, 4, 5), note="FY26 Rs 1.50 recommended (AR26). FY27E+ judgement.")
put(wp, 21, "Dividend paid in the year (prior-year DPS x shares)", [159.35, 159.53, "=C20*Inputs!$B$6", "=D20*Inputs!$B$6", "=E20*Inputs!$B$6", "=F20*Inputs!$B$6"], note="FY25A/FY26A cash flow statement. H1FY27 paid Rs 239.67 Cr.")
put(wp, 22, "DPS payout (% of parent PAT)", f("={c}20*Inputs!$B$6/{c}14"), fmt="0.0%")
put(wp, 23, "DPS payout (% of look-through attributable PAT)", f("={c}20*Inputs!$B$6/'Look-through'!{c}18"), fmt="0.00%")
put(wp, 24, "Yield on opening liquid assets (%)", [None, "=C8/B29", 0.09, "=Inputs!$B$24", "=Inputs!$B$24", "=Inputs!$B$24"], fmt="0.0%", inp_cols=(2,), note="FY27E 9%: H1FY27 interest Rs 110 Cr on a liquid pool that grew from Rs 2.4k to Rs 4.7k Cr.")
put(wp, 25, "Dividend yield on CMP", f("={c}20/Inputs!$B$5"), fmt="0.00%")
sec(wp, 26, "Balance sheet (cost basis for subsidiaries)")
put(wp, 27, "Capital infused into subsidiaries (ex-Bajaj Finance warrants)", [None, None, 760, 600, 500, 400], inp_cols=(2, 3, 4, 5), note="H1FY27 actual Rs 380 Cr; mainly Asset Management, Alternate Investments, Health and Ventures. Judgement.")
put(wp, 28, "Bajaj Finance warrant payments", [None, None, 1450, 4350, 0, 0], note="Rs 5,800 Cr: 25% on allotment (FY27E), 75% on conversion (FY28E), per the house model timing.")
put(wp, 29, "Liquid assets (cash, bank, other investments)", [2159.15, 2400.95, "=C29+D14-D21-D27-D28", "=D29+E14-E21-E27-E28", "=E29+F14-F21-F27-F28", "=F29+G14-G21-G27-G28"],
    note="FY25A/FY26A: AR26 balance sheet (cash + bank + other investments). Sep-26 actual Rs 4,723 Cr.")
put(wp, 30, "Investments in subsidiaries and JV at cost", [5743.89, 7261.33, "=C30+D27+D28", "=D30+E27+E28", "=E30+F27+F28", "=F30+G27+G28"], note="AR26 Note 6. Rs 7,641.34 Cr at Sep-26.")
put(wp, 31, "Other net assets (PPE, receivables less liabilities)", [468.85, 519.12, "=C31", "=D31", "=E31", "=F31"], note="Balancing item of the reported balance sheet; held flat.")
put(wp, 32, "Equity", [8371.89, 10181.40] + f("={c}29+{c}30+{c}31", cols="DEFG"), bold=True, note="FY25A/FY26A tie the audited balance sheet (Rs 12,901.80 Cr at Sep-26).")
put(wp, 33, "Check: forecast equity roll (prior equity + PAT - dividends - equity)", [None, None] + f("={p}32+{c}14-{c}21-{c}32", cols="DEFG")[0:0] + ["=C32+D14-D21-D32", "=D32+E14-E21-E32", "=E32+F14-F21-F32", "=F32+G14-G21-G32"], note="Must be ~0.00 (ESOP issues ignored).")
put(wp, 34, "Parent equity net of cost of subsidiaries (residual 'standalone' bucket)", f("={c}32-{c}30"), note="Netting rule: the cost of each investee is valued on its own SOTP line, so only this residual enters NAV.")
put(wp, 35, "Of which liquid assets", f("={c}29"))

# ------------------------------------------------------------------ Look-through
wlt = sheet("Look-through", "LOOK-THROUGH EARNINGS AND BOOK VALUE - what the consolidated numbers imply", {"I": 90})
yrhdr(wlt, 3, "Rs Crore unless stated")
sec(wlt, 4, "Attributable PAT bridge")
put(wlt, 5, "Bajaj Finance consolidated attributable PAT", f("='Bajaj Finance'!{c}13"))
put(wlt, 6, "BFS stake in Bajaj Finance (period-end %)", f("='Bajaj Finance'!{c}17"), fmt="0.00%")
put(wlt, 7, "(a) Share of Bajaj Finance profit", f("={c}5*{c}6"))
put(wlt, 8, "Bajaj General PAT (Indian GAAP)", f("='Bajaj General'!{c}15"))
put(wlt, 9, "Bajaj Life PAT (Indian GAAP)", f("='Bajaj Life'!{c}8"))
put(wlt, 10, "BFS holding in insurers (%)", f("='Bajaj General'!{c}20"), fmt="0.00%")
put(wlt, 11, "(b) Share of insurers' profit (Indian GAAP)", f("=({c}8+{c}9)*{c}10"))
put(wlt, 12, "Parent PAT", f("=Parent!{c}14"))
put(wlt, 13, "Less: dividends from subsidiaries (eliminated)", f("=-(Parent!{c}5+Parent!{c}6+Parent!{c}7)"))
put(wlt, 14, "(c) Parent net contribution (interest and other income less costs and tax)", f("={c}12+{c}13"))
put(wlt, 15, "(d) Emerging businesses and Ind AS / consolidation adjustments", ["=B17-B7-B11-B14", "=C17-C7-C11-C14",
    "='Q2FY27 Actuals'!E34+Inputs!$B$30", "=Inputs!$B$31", "=Inputs!$B$31", "=Inputs!$B$31"],
    note="FY25A/FY26A balancing to reported. FY27E = H1 actual balancing + H2E judgement. Mostly emerging-business losses and the Ind AS vs Indian GAAP gap at the insurers.")
put(wlt, 16, "Attributable PAT to BFS shareholders (look-through)", f("={c}7+{c}11+{c}14+{c}15"), bold=True)
put(wlt, 17, "Reported attributable PAT (BFS consolidated)", [8872.31, 9800.97, None, None, None, None], note="Q4FY26 filing Annexure A.")
put(wlt, 18, "Attributable PAT used (reported for actuals, bridge for estimates)", ["=B17", "=C17", "=D16", "=E16", "=F16", "=G16"], bold=True)
put(wlt, 19, "Consolidated EPS (Rs, on period shares)", f("={c}18/Inputs!$B$6"), note="FY26A reported basic EPS Rs 61.33 (weighted shares 159.8 Cr).")
put(wlt, 20, "EPS growth (%)", [None] + f("={c}19/{p}19-1", skip=1)[1:], fmt="0.0%")
put(wlt, 21, "Share of attributable profit - Bajaj Finance (%)", f("={c}7/{c}18"), fmt="0.0%")
put(wlt, 22, "Share of attributable profit - insurers (%)", f("={c}11/{c}18"), fmt="0.0%")
put(wlt, 23, "Cash dividends received from subsidiaries as % of attributable PAT", f("=-{c}13/{c}18"), fmt="0.0%", note="Unlike Cholamandalam's holding company, a sizeable share of group profit is upstreamed in cash.")
sec(wlt, 25, "Memo: consolidated PAT incl. non-controlling interest")
put(wlt, 26, "Reported consolidated PAT (total)", [17557.64, 19669.47, None, None, None, None], note="Q4FY26 Annexure A.")
put(wlt, 27, "Implied minority share (%)", ["=1-B17/B26", "=1-C17/C26", None, None, None, None], fmt="0.0%")
sec(wlt, 29, "Look-through book value")
put(wlt, 30, "BFS share of Bajaj Finance standalone net worth", f("='Bajaj Finance'!{c}20"))
put(wlt, 31, "BFS share of Bajaj General net worth (Ind AS)", f("='Bajaj General'!{c}23"))
put(wlt, 32, "BFS share of Bajaj Life net worth (Ind AS)", f("='Bajaj Life'!{c}14"))
put(wlt, 33, "Parent net assets excluding subsidiary cost", f("=Parent!{c}34"))
put(wlt, 34, "Consolidation adjustments (balancing FY25A/26A; FY26A ratio to Bajaj Finance share thereafter)",
    ["=B35-SUM(B30:B33)", "=C35-SUM(C30:C33)"] + ["=$C$34/$C$30*{c}30".format(c=c) for c in "DEFG"],
    note="Mostly Bajaj Finance consolidated book above standalone (Bajaj Housing Finance retained earnings above cost) and Ind AS vs Indian GAAP at the insurers.")
put(wlt, 35, "Look-through book value (reported equity attributable for actuals)", [72395.31, 77914.53] + f("=SUM({c}30:{c}34)", cols="DEFG"), bold=True, note="Reported: AR26 / Q4FY26 filing; Rs 83,974.42 Cr at Sep-26.")
put(wlt, 36, "Look-through BVPS (Rs)", f("={c}35/Inputs!$B$6"))
put(wlt, 37, "Look-through RoE (%) on average book", [None] + f("={c}18/AVERAGE({p}35,{c}35)", skip=1)[1:], fmt="0.0%")
sec(wlt, 39, "BFS valuation on look-through numbers (at CMP)")
put(wlt, 40, "P/E on attributable EPS (x)", f("=Inputs!$B$5/{c}19"), fmt="0.0", note="Table column only; text in the report uses book and embedded value.")
put(wlt, 41, "P/B on look-through BVPS (x)", f("=Inputs!$B$5/{c}36"), fmt="0.00")
put(wlt, 42, "Bajaj Finance P/E at its own CMP (x)", f("=Inputs!$B$4/'Bajaj Finance'!{c}8"), fmt="0.0")
put(wlt, 43, "Bajaj Finance P/B at its own CMP (x)", f("=Inputs!$B$4/'Bajaj Finance'!{c}11"), fmt="0.00")
put(wlt, 44, "BFS P/E as % of Bajaj Finance P/E", f("={c}40/{c}42"), fmt="0%")

# ------------------------------------------------------------------ SOTP
wsx = sheet("SOTP", "BFS SUM-OF-THE-PARTS - NAV, holding-company discount and fair value", {"A": 66, "B": 14, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 70})
for i, h in enumerate(["Rs Crore unless stated", "Bear", "Base", "Bull", "At market"]):
    c = wsx.cell(3, 1 + i, h); c.font = WHITE; c.fill = HDR; c.alignment = Alignment(horizontal="center" if i else "left")


def ps(r, lab, vals, fmt="#,##0.00", bold=False, note=None):
    wsx.cell(r, 1, lab)
    if bold:
        wsx.cell(r, 1).font = BOLD
    for i, v in enumerate(vals):
        if v is None:
            continue
        c = wsx.cell(r, 2 + i, v)
        c.number_format = fmt
        c.font = Font(bold=bold, color=("000000" if isinstance(v, str) and v.startswith("=") else "0000FF"))
    if note:
        wsx.cell(r, 8, note).font = Font(italic=True, color="7F7F7F", size=9)


def four(t):
    return [t.format(c=c) for c in "BCDE"]


sec(wsx, 4, "1. Bajaj Finance (51.3%, listed)")
ps(5, "Bajaj Finance FY28E adjusted book value per share (Rs)", ["='Bajaj Finance'!E9"] * 4)
ps(6, "Target P/ABV on FY28E ABV (x)", [3.6, "=Inputs!B18", 5.2, "=Inputs!B4/'Bajaj Finance'!E9"], fmt="0.00", note="Base links to Inputs!B18. Market column = CMP / FY28E ABV, i.e. Bajaj Finance valued at CMP.")
ps(7, "Bajaj Finance value per share (Rs)", four("={c}5*{c}6"))
ps(8, "BFS shares held, incl. warrant conversion (Cr)", ["='Bajaj Finance'!$E$16"] * 4, fmt="#,##0.0000", note="319.37 Cr + 5.74 Cr warrant shares; the Rs 5,800 Cr paid is deducted in the parent residual (section 3).")
ps(9, "Value of Bajaj Finance stake", four("={c}7*{c}8"), bold=True)
sec(wsx, 11, "2. Insurance (77.33% each, unlisted)")
ps(12, "Bajaj Life FY27E embedded value", ["='Bajaj Life'!$D$9"] * 4)
ps(13, "Bajaj Life FY27E VNB", ["='Bajaj Life'!$D$6"] * 4)
ps(14, "Multiple of VNB (x)", [9.0, "=Inputs!B19", 18.0, "=Inputs!B19"], fmt="0.0", note="Market column held at base - no market price exists.")
ps(15, "Bajaj Life value (100%)", four("={c}12+{c}13*{c}14"))
ps(16, "BFS share of Bajaj Life", four("={c}15*Inputs!$B$12"), bold=True)
ps(17, "Bajaj General FY27E net worth (Ind AS)", ["='Bajaj General'!$D$16"] * 4)
ps(18, "Target P/B (x)", [3.0, "=Inputs!B20", 5.5, "=Inputs!B20"], fmt="0.00")
ps(19, "Bajaj General value (100%)", four("={c}17*{c}18"))
ps(20, "BFS share of Bajaj General", four("={c}19*Inputs!$B$11"), bold=True)
sec(wsx, 22, "3. Emerging businesses and parent residual (netted for investee carrying cost)")
ps(23, "Emerging businesses at BFS cost (Mar-26 + capital infused FY27E-28E)", ["=Inputs!$B$15+Parent!$D$27+Parent!$E$27"] * 4)
ps(24, "Multiple of cost (x)", [0.5, "=Inputs!B21", 1.5, "=Inputs!B21"], fmt="0.00")
ps(25, "Value of emerging businesses", four("={c}23*{c}24"), bold=True)
ps(26, "Parent liquid assets and other net assets, Mar-28E", ["=Parent!$E$34"] * 4, note="After paying Rs 5,800 Cr for the warrants and funding the emerging businesses; includes dividends received in FY27E-28E.")
ps(27, "Total other", four("={c}25+{c}26"), bold=True)
sec(wsx, 29, "4. NAV, discount and fair value")
ps(30, "Gross asset value (NAV)", four("={c}9+{c}16+{c}20+{c}27"), bold=True)
ps(31, "NAV per BFS share (Rs)", four("={c}30/Inputs!$B$6"), bold=True)
ps(32, "Holding-company discount", [0.35, "=Inputs!B22", 0.15, "=1-Inputs!B5/E31"], fmt="0.0%", note="Market column = discount implied by CMP (Bajaj Finance at CMP; insurers and others at base).")
ps(33, "Fair value per BFS share (Rs)", ["=B31*(1-B32)", "=C31*(1-C32)", "=D31*(1-D32)", "=Inputs!B5"], bold=True)
ps(34, "CMP (Rs)", ["=Inputs!$B$5"] * 4)
ps(35, "Upside / (downside) to CMP", ["=B33/B34-1", "=C33/C34-1", "=D33/D34-1", None], fmt="0.0%", bold=True)
ps(36, "Fair value: implied multiple of FY28E look-through EPS (x)", four("={c}33/'Look-through'!$E$19"), fmt="0.0")
ps(37, "Fair value: implied P/B on FY27E look-through BVPS (x)", four("={c}33/'Look-through'!$D$36"), fmt="0.00")
sec(wsx, 39, "5. Market-implied checks (all at CMP)")
ps(40, "BFS market capitalisation", ["=Inputs!B5*Inputs!B6"])
ps(41, "Market value of BFS's Bajaj Finance stake today (CMP x 319.37 Cr shares)", ["=Inputs!B4*Inputs!B7"])
ps(42, "BFS market cap as % of the Bajaj Finance stake alone", ["=B40/B41"], fmt="0.0%", note="Market ascribes less to ALL of BFS (incl. insurers and emerging businesses) than to the Bajaj Finance stake alone.")
ps(43, "Implied value of everything other than Bajaj Finance (market cap - stake)", ["=B40-B41"], note="Negative = the market is paying nothing for the insurers and charging a discount on Bajaj Finance as well.")
ps(44, "Discount to NAV at market (section 4, market column)", ["=E32"], fmt="0.0%", bold=True)
ps(45, "Discount to the Bajaj Finance stake alone at market", ["=1-B40/B41"], fmt="0.0%")
ps(46, "Allianz exit: price paid for 1.01% of each insurer (Rs Cr, Jan-2026)", [939], fmt="#,##0", note="AR26 MD&A p.57: Rs 939 Cr for the 1.01% stake, both insurers. Total Allianz buy-out Rs 24,180 Cr for 26%.")
ps(47, "Implied value of 100% of Bajaj General + Bajaj Life at that price (Rs Cr)", ["=B46/0.0101"], fmt="#,##0", note="Both insurers combined (939 for 1.01% of each, as disclosed).")
ps(48, "SOTP base value of 100% of both insurers (Rs Cr)", ["=C15+C19"], fmt="#,##0")
ps(49, "SOTP base as a multiple of the Allianz-exit value (x)", ["=B48/B47"], fmt="0.00", note="Close to 1.0x means the insurance lines are carried at roughly the price paid by the group in Jan-2026.")
sec(wsx, 51, "6. Sensitivity - fair value per BFS share (Rs): holding discount (down) x Bajaj Finance P/ABV on FY28E (across)")
mults = [3.6, 4.0, 4.5, 5.0, 5.4]
discs = [0.15, 0.20, 0.25, 0.30, 0.35, 0.40]
wsx.cell(52, 1, "Discount \\ P/ABV").font = BOLD
for j, m in enumerate(mults):
    c = wsx.cell(52, 2 + j, m); c.number_format = '0.0"x"'; c.font = BOLD; c.fill = SEC
for i, d in enumerate(discs):
    c = wsx.cell(53 + i, 1, d); c.number_format = "0%"; c.font = BOLD; c.alignment = Alignment(horizontal="right")
    for j in range(len(mults)):
        col = L(2 + j)
        cell = wsx.cell(53 + i, 2 + j, f"=(('Bajaj Finance'!$E$9*{col}$52*'Bajaj Finance'!$E$16+$C$16+$C$20+$C$27)/Inputs!$B$6)*(1-$A{53+i})")
        cell.number_format = "#,##0"
sec(wsx, 60, "7. Sensitivity - fair value per share (Rs): Bajaj General P/B (down) x discount (across), Bajaj Finance at base multiple")
ds2 = [0.15, 0.20, 0.25, 0.30, 0.35]
wsx.cell(61, 1, "Bajaj General P/B \\ Discount").font = BOLD
for j, d in enumerate(ds2):
    c = wsx.cell(61, 2 + j, d); c.number_format = "0%"; c.font = BOLD; c.fill = SEC
for i, pb in enumerate([2.0, 3.0, 4.3, 5.5, 7.0]):
    c = wsx.cell(62 + i, 1, pb); c.number_format = '0.0"x"'; c.font = BOLD; c.alignment = Alignment(horizontal="right")
    for j in range(len(ds2)):
        col = L(2 + j)
        cell = wsx.cell(62 + i, 2 + j, f"=(($C$9+$C$16+$A{62+i}*$C$17*Inputs!$B$11+$C$27)/Inputs!$B$6)*(1-{col}$61)")
        cell.number_format = "#,##0"
sec(wsx, 68, "8. NAV per share trajectory at base multiples (Bajaj Finance at base P/ABV on each year's ABV; insurers at base)")
for i, y in enumerate(YEARS[1:]):
    c = wsx.cell(69, 2 + i, y); c.font = WHITE; c.fill = HDR; c.alignment = Alignment(horizontal="center")
wsx.cell(69, 1, "").fill = HDR
traj = [(70, "Bajaj Finance stake value", lambda cc: f"='Bajaj Finance'!{cc}9*Inputs!$B$18*'Bajaj Finance'!{cc}16"),
        (71, "Bajaj Life stake value (EV + multiple x VNB)", lambda cc: f"=('Bajaj Life'!{cc}9+'Bajaj Life'!{cc}6*Inputs!$B$19)*Inputs!$B$12"),
        (72, "Bajaj General stake value", lambda cc: f"='Bajaj General'!{cc}16*Inputs!$B$20*Inputs!$B$11"),
        (73, "Emerging businesses at cost", lambda cc: ("=Inputs!$B$15*Inputs!$B$21" if cc == "C" else f"=(Inputs!$B$15+SUM(Parent!$D$27:{cc}$27))*Inputs!$B$21")),
        (74, "Parent liquid assets and other net assets", lambda cc: f"=Parent!{cc}34"),
        (75, "NAV", None), (76, "NAV per share (Rs)", None), (77, "Fair value per share at base discount (Rs)", None)]
for r, lab, fn in traj:
    wsx.cell(r, 1, lab)
    for i, cc in enumerate("CDEFG"):
        col = 2 + i
        if fn:
            cell = wsx.cell(r, col, fn(cc))
        elif r == 75:
            cell = wsx.cell(r, col, f"=SUM({L(col)}70:{L(col)}74)")
        elif r == 76:
            cell = wsx.cell(r, col, f"={L(col)}75/Inputs!$B$6")
        else:
            cell = wsx.cell(r, col, f"={L(col)}76*(1-Inputs!$B$22)")
        cell.number_format = "#,##0"
for r in (75, 76, 77):
    wsx.cell(r, 1).font = BOLD
wsx.cell(78, 1, "NAV per share CAGR FY26A-FY30E").font = BOLD
wsx.cell(78, 6, "=(F76/B76)^(1/4)-1").number_format = "0.0%"
wsx["A79"] = ("Note: each year reuses that year's book, EV, VNB and parent cash, so the trajectory shows how NAV compounds if the multiples hold; the FY26A column holds the warrant "
              "payments inside parent cash while warrant shares only appear from FY28E. The valuation date for the fair value in section 4 is a 12-month view on FY28E ABV.")
wsx["A79"].font = Font(italic=True, size=9)

# ------------------------------------------------------------------ Peers
wk = sheet("Holdco Peers", "HOLDING-COMPANY COMPARISON - structure and discount", {"A": 30, "B": 40, "C": 22, "D": 26, "E": 60})
for i, h in enumerate(["Holding company", "Main holdings", "Control", "Observed discount to NAV", "Status / comment"]):
    c = wk.cell(3, 1 + i, h); c.font = WHITE; c.fill = HDR
peers = [
    ("Bajaj Finserv (BFS)", "Bajaj Finance 51.3% (listed, ~80% of base NAV); Bajaj General 77.33% and Bajaj Life 77.33% (unlisted); emerging businesses", "Controlling; unregistered CIC; consolidates all", "=SOTP!B44", "Computed on SOTP tab at the CMPs entered on Inputs (prices not same-day)."),
    ("Cholamandalam Financial Holdings (CFHL)", "Cholamandalam Investment 43.75% (listed, ~95% of NAV); Chola MS General 60% (unlisted)", "De-facto control; CIC-ND-SI", 0.613, "From the in-house CFHL holdco model (24-Dec-2026): 61.3% at CMPs of 17/22-Dec. Pays only ~3% of the listed investee's profit up as dividends."),
    ("Bajaj Holdings & Investment", "Bajaj Auto, Bajaj Finserv, Maharashtra Scooters (all listed) plus an investment portfolio", "Promoter-group; stakes ~39-52%", "~25-35% recent; ~49-52% FY24-25", "From public commentary (not filings) - indicative only; recompute before publishing."),
    ("Tata Investment Corporation", "Listed and unlisted Tata-group and other investments", "Minority holdings", "Not computed", "Structure only."),
    ("Jio Financial Services", "Operating NBFC and insurance subsidiaries plus JVs", "Controlling, operating", "Not comparable", "Valued on SOTP in the in-house Jio model; not a pure investment holdco."),
]
for r, p in enumerate(peers, start=4):
    for i, v in enumerate(p):
        c = wk.cell(r, 1 + i, v)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if i == 3 and (isinstance(v, float) or (isinstance(v, str) and v.startswith("="))):
            c.number_format = "0.0%"
    wk.row_dimensions[r].height = 62
wk["A10"] = ("Why BFS's discount is narrower than CFHL's: (1) it receives real cash - Rs 3,404 Cr of dividends in H1FY27 alone against parent costs of ~Rs 500 Cr; (2) it owns the minority-protected "
             "listed stake directly and funds growth capital itself (warrants, insurer buy-out); (3) NAV is diversified across a lender, two insurers and an asset manager. "
             "Against that, ~80% of NAV is still one listed stock and the market already prices that stock richly.")
wk["A10"].alignment = Alignment(wrap_text=True, vertical="top")
wk.merge_cells("A10:E13")

# ------------------------------------------------------------------ Q2FY27 actuals
wq = sheet("Q2FY27 Actuals", "REPORTED Q1/Q2FY27 RESULTS (BSE filings 31-Jul-2026 and 3-Nov-2026) AND TIE-OUT", {"I": 80})
for i, h in enumerate(["Rs Crore unless stated", "Q2FY26", "Q1FY27", "Q2FY27", "H1FY27", "H1FY26"]):
    c = wq.cell(3, 1 + i, h); c.font = WHITE; c.fill = HDR; c.alignment = Alignment(horizontal="center" if i else "left")


def putq(r, label, vals, fmt="#,##0.00", bold=False, note=None):
    wq.cell(r, 1, label)
    if bold:
        wq.cell(r, 1).font = BOLD
    for i, v_ in enumerate(vals):
        if v_ is None:
            continue
        c = wq.cell(r, 2 + i, v_)
        c.number_format = fmt
        c.font = Font(bold=bold, color=("000000" if isinstance(v_, str) and v_.startswith("=") else "0000FF"))
    if note:
        wq.cell(r, 8, note).font = Font(italic=True, color="7F7F7F", size=9)


sec(wq, 4, "Consolidated (attributable split)", 6)
putq(5, "Consolidated PAT (total)", [4746.47, 6296.67, 5952.01, "=C5+D5", 10075.64], note="Q2 filing p5 / press release.")
putq(6, "  Owners of the company", [2244.10, 3132.35, 2757.66, "=C6+D6", 5033.15], bold=True, note="H1FY27 Rs 5,890.01 Cr (+17%).")
putq(7, "  Non-controlling interest", [2502.37, 3164.32, 3194.35, "=C7+D7", 5042.49])
putq(8, "Owners' EPS (Rs)", [14.05, 19.60, 17.22, 36.79, 31.51])
sec(wq, 10, "Investees (press release pages)", 6)
putq(11, "Bajaj Finance consolidated PAT (total)", [4948, "=E11-D11", 6367, 12447, 9713], fmt="#,##0", note="H1FY27 Rs 12,447 Cr (+28%).")
putq(12, "Bajaj Housing Finance PAT (standalone)", [643, "=E12-D12", 757, 1472, 1226], fmt="#,##0")
putq(13, "BFS stake in Bajaj Finance", [0.5132, 0.5130, 0.5130, 0.5130, 0.5132], fmt="0.00%", note="51.30% per Q2FY27 note 1; 51.32% at Mar-26.")
putq(14, "BHFL minority share inside Bajaj Finance", ["=Inputs!$B$14"] * 5, fmt="0.0%")
putq(15, "Bajaj Finance PAT attributable to its own owners", [f"={c}11-{c}14*{c}12" for c in "BCDEF"], fmt="#,##0", note="Bajaj Finance PAT less the 13.3% BHFL minority.")
putq(16, "Bajaj General gross written premium", [6413, "=E16-D16", 7056, 12845, 11615], fmt="#,##0")
putq(17, "Bajaj General PAT (Indian GAAP)", [517, "=E17-D17", 420, 898, 1177], fmt="#,##0", note="Q2 claim ratio 83.7% (74.2% ex NATCAT and tender business); combined ratio 104.5%; solvency 229%.")
putq(18, "Bajaj Life gross written premium", [8366, "=E18-D18", 10276, 17675, 13844], fmt="#,##0")
putq(19, "Bajaj Life value of new business", [367, "=E19-D19", 512, 783, 512], fmt="#,##0", bold=True, note="Q2 VNB +40%; solvency 255%.")
putq(20, "Bajaj Life PAT (Indian GAAP)", [13, "=E20-D20", 55, 106, 184], fmt="#,##0")
putq(21, "Emerging businesses loss disclosed (Direct, Health, Asset Mgmt, Alternate Inv.)", [None, None, -144, None, None], fmt="#,##0", note="Q2FY27 release: loss of Rs 144 Cr, 'as envisaged'.")
putq(22, "BFS holding in the insurers", [0.74, 0.7733, 0.7733, 0.7733, 0.74], fmt="0.00%")
sec(wq, 24, "Standalone parent", 6)
putq(25, "Parent PAT", [1085.18, 1117.60, 1458.53, "=C25+D25", 1415.10])
putq(26, "Parent dividend income", [1405.21, 1488.27, 1916.19, "=C26+D26", 1788.45], note="Q1FY27: Bajaj General Rs 1,925 Cr x 77.33%. Q2FY27: Rs 6.00 x 319.37 Cr from Bajaj Finance. H1FY26 = Rs 383.24 Cr (Q1) + Rs 1,405.21 Cr (Q2).")
sec(wq, 28, "Tie-out of owners' PAT: share of Bajaj Finance + share of insurers (Indian GAAP) + parent ex-dividend", 6)
putq(29, "(a) Stake x Bajaj Finance attributable PAT", [f"={c}13*{c}15" for c in "BCDEF"], fmt="#,##0")
putq(30, "(b) Holding x (Bajaj General + Bajaj Life PAT)", [f"={c}22*({c}17+{c}20)" for c in "BCDEF"], fmt="#,##0")
putq(31, "(c) Parent PAT less dividend income", [f"={c}25-{c}26" for c in "BCDEF"], fmt="#,##0")
putq(32, "Modelled owners' PAT before other items", [f"={c}29+{c}30+{c}31" for c in "BCDEF"], fmt="#,##0", bold=True)
putq(33, "Reported owners' PAT", [f"={c}6" for c in "BCDEF"], fmt="#,##0")
putq(34, "(d) Difference: emerging losses, Ind AS vs Indian GAAP at insurers, other", [f"={c}33-{c}32" for c in "BCDEF"], fmt="#,##0", bold=True,
     note="Q2FY27 -367 includes the disclosed Rs 144 Cr emerging loss and unrealised MTM of Rs 177 Cr (Ind AS). The bridge stays negative every period; H1FY27 flows to the Look-through tab.")
sec(wq, 36, "Balance sheet (consolidated)", 6)
putq(37, "Equity attributable to owners: Mar-26 / Sep-26", [None, 77914.53, 83974.42, None, None], note="Q2 filing p7. +Rs 6,060 Cr in H1 (profit 5,890, OCI, ESOP, less Rs 240 Cr dividend).")
putq(38, "Non-controlling interest: Mar-26 / Sep-26", [None, 63050.75, 67391.50, None, None])
putq(39, "Bajaj General capital employed (segment): Mar-26 / Sep-26", [None, 10445.07, 9143.00, None, None])
putq(40, "Bajaj Life capital employed (segment): Mar-26 / Sep-26", [None, 3100.24, 2364.15, None, None])
sec(wq, 42, "FY27E check against model", 6)
putq(43, "Model FY27E attributable PAT", [None, None, None, "='Look-through'!D18", None], fmt="#,##0")
putq(44, "H1FY27 actual", [None, None, None, "=E6", None], fmt="#,##0")
putq(45, "Implied H2FY27E", [None, None, None, "=E43-E44", None], fmt="#,##0", bold=True)
putq(46, "H2E as multiple of H1 actual", [None, None, None, "=E45/E44", None], fmt='0.00"x"', note="H2 looks stronger than H1 mainly because parent tax on the H1 dividends (Rs 3,404 Cr) falls in H1 while H2 has none; Bajaj Finance's own H2 is only ~1.1x H1.")

# ------------------------------------------------------------------ Summary
wsm = wb.create_sheet("Summary", 0)
wsm.sheet_view.showGridLines = False
wsm.column_dimensions["A"].width = 54
for c in "BCDEFG":
    wsm.column_dimensions[c].width = 13
wsm["A1"] = "BAJAJ FINSERV LTD (NSE: BAJAJFINSV | BSE: 532978) - HOLDCO MODEL SUMMARY"
wsm["A1"].font = Font(bold=True, size=13, color=NAVY)
wsm["A2"] = ("Unregistered core investment company: 51.3% of Bajaj Finance (which holds 86.7% of Bajaj Housing Finance), 77.33% of Bajaj General Insurance and of Bajaj Life Insurance, plus emerging businesses "
             "(Direct, Health, Asset Management, Alternate Investments). Working model = parent + three investees + look-through bridge + SOTP. Sources and judgement inputs on 'Inputs'.")
wsm["A2"].alignment = Alignment(wrap_text=True, vertical="top")
wsm.merge_cells("A2:G3")
wsm.row_dimensions[2].height = 36
yrhdr(wsm, 5, "Rs Crore unless stated")
sm = [
    (6, "Attributable PAT (reported for actuals, look-through for estimates)", "='Look-through'!{c}18", "#,##0"),
    (7, "Consolidated EPS (Rs)", "='Look-through'!{c}19", "#,##0.0"),
    (8, "  of which Bajaj Finance (%)", "='Look-through'!{c}21", "0%"),
    (9, "  of which insurers (%)", "='Look-through'!{c}22", "0%"),
    (10, "BFS stake in Bajaj Finance (%)", "='Bajaj Finance'!{c}17", "0.0%"),
    (11, "Dividend received from subsidiaries", "=Parent!{c}5+Parent!{c}6+Parent!{c}7", "#,##0"),
    (12, "BFS parent PAT", "=Parent!{c}14", "#,##0"),
    (13, "BFS DPS (Rs)", "=Parent!{c}20", "0.00"),
    (14, "Look-through book value per share (Rs)", "='Look-through'!{c}36", "#,##0"),
    (15, "P/E on look-through EPS at CMP (x)", "='Look-through'!{c}40", "0.0"),
    (16, "P/B on look-through BVPS at CMP (x)", "='Look-through'!{c}41", "0.00"),
]
for r, lab, tpl, fm in sm:
    wsm.cell(r, 1, lab)
    for i, c in enumerate("BCDEFG"):
        cell = wsm.cell(r, 2 + i, tpl.format(c=c))
        cell.number_format = fm
sec(wsm, 18, "Valuation (SOTP tab)")
val = [(19, "BFS CMP (Rs)", "=Inputs!B5", "#,##0.0"),
       (20, "NAV per share - base (Rs)", "=SOTP!C31", "#,##0"),
       (21, "Discount to NAV at market", "=SOTP!B44", "0.0%"),
       (22, "Base holding discount assumed", "=Inputs!B22", "0%"),
       (23, "Fair value per share - Bear / Base / Bull (Rs)", "=SOTP!B33", "#,##0"),
       (24, "Upside to CMP - Base", "=SOTP!C35", "0.0%"),
       (25, "Bajaj Finance stake as % of base NAV", "=SOTP!C9/SOTP!C30", "0.0%"),
       (26, "Insurers as % of base NAV", "=(SOTP!C16+SOTP!C20)/SOTP!C30", "0.0%")]
for r, lab, fm_, nf in val:
    wsm.cell(r, 1, lab)
    c = wsm.cell(r, 2, fm_); c.number_format = nf
wsm["C23"] = "=SOTP!C33"; wsm["D23"] = "=SOTP!D33"
for c in ("C23", "D23"):
    wsm[c].number_format = "#,##0"
wsm["A28"] = ("FY27E-FY30E Bajaj Finance numbers are the in-house Bajaj Finance model (Nov-2026 re-base, incl. QIP and warrants). Insurer forecasts and the emerging-business drag are judgement inputs. "
              "Prices are public quotes, not same-day. No rating assigned by the model.")
wsm["A28"].font = Font(italic=True, size=9)

# ------------------------------------------------------------------ Sources
wsr = sheet("Sources", "SOURCES AND PAGE MAP", {"A": 50, "B": 110})
src = [
    ("BFS Annual Report FY2025-26 (company site PDFs)", "Standalone: balance sheet and P&L, Note 6 investments p395, Note 16 share capital, Note 32 related parties p416-417 (stakes, dividends received by subsidiary). MD&A p54-57 (insurance, EV Rs 25,299 Cr, Allianz exit Rs 939 Cr / Rs 24,180 Cr)."),
    ("Standalone FY26A", "Total income 2,076.82; dividend income 1,788.45; PAT 1,431.73; equity 10,181.40; investments in subsidiaries 7,261.33; other investments 2,392.51."),
    ("Consolidated FY26A", "Total income 150,530.38; PAT 19,669.47; attributable 9,800.97; NCI 9,868.50; equity attributable 77,914.53; NCI 63,050.75; basic EPS 61.33."),
    ("BFS Q4FY26 results (BSE 30-Apr-2026)", "Annexures A-E: consolidated results, Bajaj Finance, BHFL, Bajaj General, Bajaj Life summaries; segment capital employed; FY25 comparatives."),
    ("BFS Q1FY27 / Q2FY27 results (BSE 31-Jul and 3-Nov-2026)", "Standalone and consolidated results, segment note, stake table (51.30% / 77.33% / 80.10% / 100%), press release. Q2 consolidated PAT 5,952.01 total / 2,757.66 owners; H1 12,248.68 / 5,890.01. Q1 standalone dividend 1,488.27 (Bajaj General Rs 1,925 Cr x 77.33%)."),
    ("Bajaj Finance house model", "D:\\AI Work\\NBFCs Model\\Bajaj Finance Ltd\\Financial Model - Executive Summary r19-32, Ratios r93-104, PL r66-68, Capital Adequacy r35-55 (QIP Rs 11,700 Cr at Rs 1,025; warrants Rs 5,800 Cr at Rs 1,010 - verify against the exchange filing)."),
    ("Prices", "Public quote pages: BFS Rs 1,865 (11-Dec-2026), Bajaj Finance Rs 1,097.85 (26-Nov-2026, house model). Not same-day."),
    ("Not found", "Bajaj General embedded-value-type metrics and Bajaj Life Indian-GAAP net worth are not used; Bajaj General is valued on Ind AS segment capital employed. Bajaj Life EV is Mar-26 and is rolled forward by assumption (no Sep-26 filing in hand)."),
]
for i, (a, b) in enumerate(src, start=3):
    wsr.cell(i, 1, a).font = BOLD
    wsr.cell(i, 2, b).alignment = Alignment(wrap_text=True, vertical="top")
    wsr.row_dimensions[i].height = 48

order = ["Summary", "Inputs", "Parent", "Bajaj Finance", "Bajaj General", "Bajaj Life", "Q2FY27 Actuals", "Look-through", "SOTP", "Holdco Peers", "Sources"]
wb._sheets = [wb[n] for n in order]
for ws in wb:
    ws.freeze_panes = "B4" if ws.title not in ("Inputs", "Holdco Peers", "Sources", "SOTP", "Summary") else None
wb.save(OUT)
print("saved", OUT)
