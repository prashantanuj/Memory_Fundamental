"""Build the CFHL holding-company working model (openpyxl, live formulas).
Sources: CFHL AR FY26 (NSE archive), CIFC house model (values copied), Q1FY27 CFHL call.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L

OUT = r"D:\AI Work\Misc Research Work\Holding Companies\Cholamandalam Financial Holdings Ltd\Cholamandalam Financial Holdings - Holdco Model.xlsx"
YEARS = ["FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E"]
COLS = "BCDEFG"          # FY25A..FY30E
NAVY = "1F3864"
HDR = PatternFill("solid", fgColor=NAVY)
SEC = PatternFill("solid", fgColor="D9E2F3")
INP = PatternFill("solid", fgColor="FFF2CC")
BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
WHITE = Font(bold=True, color="FFFFFF")
thin = Side(style="thin", color="BFBFBF")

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


def put(ws, r, label, vals, fmt="#,##0.00", inp_cols=(), bold=False, start=0, note=None):
    """vals: list aligned to YEARS (None = blank); str starting '=' = formula."""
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
            c.font = Font(color="0000FF", bold=bold)       # hardcode = blue
            if i in inp_cols:
                c.fill = INP
    if note:
        ws.cell(r, 9, note).font = Font(italic=True, color="7F7F7F", size=9)


def f(template, cols=COLS, skip=0):
    """formula template with {c} current col, {p} previous col."""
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
wi["A1"] = "CHOLAMANDALAM FINANCIAL HOLDINGS LTD (CFHL) - HOLDING-COMPANY MODEL - INPUTS"
wi["A1"].font = Font(bold=True, size=13, color=NAVY)
wi.column_dimensions["A"].width = 62
wi.column_dimensions["B"].width = 16
wi.column_dimensions["C"].width = 90
wi.sheet_view.showGridLines = False
wi["A2"] = "Rs Crore unless stated. Blue = hardcoded input; yellow fill = judgement input to flex. Black = formula."
wi["A2"].font = Font(italic=True)
rows = [
    # r, label, value, fmt, note, judgement?
    (4, "CIFC (CHOLAFIN) CMP, Rs", 1729.40, "#,##0.00", "NSE price quoted for 22-Dec-2026 (public quote page). Overwrite with live quote.", True),
    (5, "CFHL (CHOLAHLDNG) CMP, Rs", 1400.70, "#,##0.00", "Quote of 17-Dec-2026 (public quote page; 8-Dec 1,421.5). Note date mismatch with CIFC price - refresh both on one day.", True),
    (6, "CFHL equity shares (Cr, FV Re 1)", 18.78, "#,##0.00", "AR26 p110 / p112: equity share capital Rs 18.78 Cr at FV Re 1. Consolidated EPS 130.01 = 2,441.29 / 18.78.", False),
    (7, "CFHL holding in CIFC (Cr shares)", 37.28858890, "#,##0.0000", "AR26 p120 Note 5: 37,28,85,889 shares of FV Rs 2; cost Rs 1,009.91 Cr. 43.76% at Mar-26 (AOC-1, p44).", False),
    (8, "CFHL holding in Chola MS General Insurance (Cr shares)", 17.92828610, "#,##0.0000", "AR26 p120: 17,92,82,861 shares of FV Rs 10; cost Rs 265.24 Cr; 60.00%.", False),
    (9, "Chola MS total shares (Cr)", 29.881, "#,##0.000", "Share capital Rs 298.81 Cr / FV Rs 10 (AR26 p44, AOC-1).", False),
    (10, "Chola MS holding % (formula)", "=B8/B9", "0.00%", "= 60.0%", False),
    (11, "Cholamandalam MS Risk Services (JV, 49.5%) - share of net worth", 28.05, "#,##0.00", "AOC-1 Part B (p44): net worth attributable Rs 28.05 Cr; carrying cost Rs 0.99 Cr.", False),
    (12, "Strategic equity investments at FVTOCI (Carborundum, Kartik Inv., Murugappa Mgmt Svcs)", 17.32, "#,##0.00", "AR26 p120 Note 5: 0.47 + 4.58 + 12.27 = Rs 17.32 Cr (fair value).", False),
    (13, "Cost of investments in subsidiaries + JV (netted from parent equity)", 1276.14, "#,##0.00", "1,009.91 + 265.24 + 0.99 (Note 5). Netting rule per SOTP double-counting methodology.", False),
    (14, "CIFC consolidated / standalone PAT factor", 1.0025, "0.0000", "CIFC consol PAT Rs 5,232.61 Cr vs standalone Rs 5,219.59 Cr (FY26A, CIFC house model). Held flat.", True),
    (16, "VALUATION - CIFC target P/ABV on FY28E ABV (x) - Base", 3.8, "0.00", "Base multiple applied to Mar-28E ABV/sh (Rs 524.84). Bear 3.0x / Bull 4.5x on SOTP tab. CMP-implied on same basis = 3.3x.", True),
    (17, "VALUATION - Chola MS target P/B on FY27E net worth (x) - Base", 1.8, "0.00", "Insurer with FY26A ROE ~8% (Ind AS) and a sub-par FY27E: valued near the low end of listed GI peers. Flex 1.0-2.8x.", True),
    (18, "VALUATION - holding-company discount to SOTP value - Base", 0.50, "0%", "CFHL is at ~60%+ now (SOTP tab). Base assumes narrowing to 50%; Bajaj Holdings has traded ~25-35% (recent) to ~50% (FY24-25) per public commentary.", True),
    (20, "Parent: deposit yield on cash & bank balances", 0.065, "0.0%", "FY26A: Rs 4.91 Cr interest on avg ~Rs 87 Cr cash & deposits = ~5.6%; 6.5% assumed (cash builds).", True),
    (21, "Parent: service income (Rs Cr p.a.)", 10.0, "#,##0.00", "Flat Rs 10.00 Cr FY25A and FY26A (group service fee).", True),
    (22, "Parent: other dividend income (Rs Cr p.a.)", 0.30, "#,##0.00", "FY26A dividend 74.88 minus CIFC 74.58 (37.29 Cr sh x Rs 2.00) = ~0.30.", True),
    (23, "Parent: opex growth (% p.a.)", 0.06, "0.0%", "FY26A opex Rs 3.89 Cr (+7%).", True),
    (24, "Parent: effective tax rate", 0.18, "0.0%", "FY26A 18.0%, FY25A 22.0% (tax leaks on dividend income).", True),
    (25, "Chola MS: net-earned / gross premium (%)", 0.74, "0.0%", "FY26A consolidated net premium 6,567.86 / gross 8,868.15 = 74.1% (AR26 p162).", True),
    (26, "Chola MS: yield on investment book (%)", 0.073, "0.0%", "Q1FY27 call: portfolio yield improved to 7.31%.", True),
    (27, "Chola MS: tax rate", 0.259, "0.0%", "FY26A tax 88.35 / PBT 341.56 = 25.9%.", True),
]
for r, lab, val, fm, note, j in rows:
    wi.cell(r, 1, lab)
    c = wi.cell(r, 2, val)
    c.number_format = fm
    if isinstance(val, str):
        pass
    else:
        c.font = BLUE
        if j:
            c.fill = INP
    wi.cell(r, 3, note).font = Font(italic=True, color="595959", size=9)
wi["A3"] = "Market data"; wi["A3"].font = BOLD
wi["A15"] = "Valuation judgements"; wi["A15"].font = BOLD
wi["A19"] = "Parent and Chola MS drivers"; wi["A19"].font = BOLD
wi["A32"] = ("Prices come from public quote pages and are NOT same-day; the CFHL and CIFC prices are 5 days apart. "
             "Refresh B4/B5 together before using the discount outputs.")
wi["A32"].font = Font(italic=True, color="C00000")
wi["A27"].value = wi["A27"].value
for _r, _lab, _val, _fm, _note in [
    (28, "CIFC QIP announced (Rs Cr): Rs 3,000 Cr equity + Rs 2,000 Cr CCDs", 5000, "#,##0", "Board 28-Oct-2026 (enabling), shareholders approved by postal ballot (e-voting closed 9-Dec-2026), issue 21-24 Dec, allotment reported ~26-Dec-2026 (press reports; exchange filing not yet seen). In-house CIFC forecasts still show an all-equity raise in FY28E - timing and mix differ."),
    (29, "CFHL pro-rata take-up of the QIP (Rs Cr)", "='Chola Fin'!C16*B28", "#,##0.0", "Stake held constant at 43.75% => CFHL funds its share of Rs 5,000 Cr (about Rs 2,190 Cr). Assumed debt-funded (CFHL has Rs 110 Cr cash); deducted in SOTP value and interest charged in Parent P&L. Whether CFHL actually participates is not confirmed."),
    (30, "Cost of borrowing to fund the take-up (pre-tax)", 0.085, "0.0%", "Judgement: AAA-rated group NBFC-type funding cost, 8.0-9.0%. Charged for 0.25 year in FY27E (allotment late Dec-2026), full year after.")]:
    wi.cell(_r, 1, _lab); _c = wi.cell(_r, 2, _val); _c.number_format = _fm
    if not isinstance(_val, str): _c.font = BLUE; _c.fill = INP
    wi.cell(_r, 3, _note).font = Font(italic=True, color="595959", size=9)

# ------------------------------------------------------------------ Chola Fin (investee)
wc = sheet("Chola Fin", "INVESTEE 1 - CHOLAMANDALAM INVESTMENT & FINANCE CO (CIFC) - values from the CIFC house model (25-Nov-2026 re-base)", {"I": 70})
yrhdr(wc, 3, "Rs Crore unless stated")
pat = [4258.53, 5219.59, 6991.44, 8660.48, 10631.09, 12887.37]
nw = [23627.40, 30404.02, 38070.36, 51553.85, 62007.94, 74718.31]
sh = [84.12, 85.24, 85.78, 88.50, 88.50, 88.50]
dps = [2, 2, 2, 2, 2, 2]
eps = [50.67, 61.83, 81.72, 98.62, 120.13, 145.62]
abv = [247.60, 315.65, 394.15, 524.84, 633.89, 765.58]
aum = [199876, 242630, 298605.9, 362281.97, 435709.95, 519856.06]
put(wc, 4, "PAT - standalone", pat, note="CIFC model Executive Summary r22. FY27E-30E = house forecast (QIP Rs 5,000 Cr in FY28E).")
put(wc, 5, "Net worth", nw, note="CIFC model BS r9.")
put(wc, 6, "Period-end shares (Cr, FV Rs 2)", sh, note="CIFC model BS r10; FY28E step-up = Rs 5,000 Cr QIP at Rs 1,842.9.")
put(wc, 7, "Dividend per share (Rs)", dps, note="Flat Rs 2.00 every year since FY2013.")
put(wc, 8, "EPS (Rs)", eps)
put(wc, 9, "Adjusted book value per share (Rs)", abv, note="(Net worth - net Stage 3) / shares.")
put(wc, 10, "Total AUM", aum)
put(wc, 11, "Book value per share (Rs)", f("={c}5/{c}6"))
put(wc, 12, "ROE on average net worth (%)", [None] + f("={c}4/AVERAGE({p}5,{c}5)", skip=1)[1:], fmt="0.0%")
sec(wc, 14, "CFHL's stake")
put(wc, 15, "CFHL shares held (Cr)", ["=Inputs!$B$7"] * 6)
put(wc, 16, "CFHL stake in CIFC (%) - period-end", f("={c}15/{c}6")[:2] + ["=$C$16"] * 4, fmt="0.00%",
    note="43.75% FY26A (43.76% in AOC-1), held CONSTANT in FY27E-FY30E: CFHL assumed to take its pro-rata share of the announced Rs 5,000 Cr QIP (Inputs!B29, about Rs 2,190 Cr), debt-funded - see Parent rows 18, 27, 32.")
put(wc, 21, "CIFC shares attributable at the stake (Cr) - valuation basis", f("={c}16*{c}6"), fmt="#,##0.0000", note="Stake x period-end shares. Used on SOTP for the CIFC stake value; dividend row 17 stays on the 37.29 Cr shares actually held.")
put(wc, 17, "Dividend received by CFHL", f("={c}15*{c}7"), note="Shares held x DPS. FY26A = Rs 74.58 Cr (ties AR26 dividend income Rs 74.88 Cr incl. ~0.30 other).")
put(wc, 18, "CFHL share of CIFC net worth", f("={c}16*{c}5"))
put(wc, 19, "CFHL share of CIFC PAT (consolidated basis)", f("={c}16*{c}4*Inputs!$B$14"))
put(wc, 20, "Dividend as % of CFHL share of PAT (CIFC payout to CFHL)", f("={c}17/{c}19"), fmt="0.0%")
wc["A22"] = ("Why this matters: CIFC retains ~97% of earnings (payout ~3%). CFHL's cash income from its largest asset is a fixed Rs 2/share x 37.29 Cr shares "
             "= Rs 74.6 Cr a year, however fast CIFC earns. The look-through earnings are 40x the cash upstreamed.")
wc["A22"].alignment = Alignment(wrap_text=True)
wc.merge_cells("A22:G23")

# ------------------------------------------------------------------ Chola MS
wm = sheet("Chola MS", "INVESTEE 2 - CHOLAMANDALAM MS GENERAL INSURANCE (60% CFHL / 40% Mitsui Sumitomo) - Ind AS basis for consolidation", {"I": 80})
yrhdr(wm, 3, "Rs Crore unless stated")
put(wm, 4, "Gross written premium", [8564, 9110, "=C4*(1+D5)", "=D4*(1+E5)", "=E4*(1+F5)", "=F4*(1+G5)"], note="AR26 p37: GWP 8,564 FY25, 9,110 FY26 (+6.4%).")
# GWP growth row
put(wm, 5, "GWP growth (%)", [None, "=C4/B4-1", "=F24/C4-1", 0.09, 0.11, 0.11], fmt="0.0%", inp_cols=(3, 4, 5),
    note="FY27E = H1FY27 actual GWP Rs 4,618 Cr (+6.1%, Q2 filing) + H2 estimate (rows 24-27).")
put(wm, 6, "Net earned premium", [None, 6567.86, "=D4*Inputs!$B$25", "=E4*Inputs!$B$25", "=F4*Inputs!$B$25", "=G4*Inputs!$B$25"],
    note="FY26A: consolidated net premium (AR26 p162, Ind AS).")
put(wm, 7, "Combined ratio (%)", [1.10, 1.152, "=1-(F27-D11-D12)/D6", 1.15, 1.125, 1.105], fmt="0.0%", inp_cols=(3, 4, 5),
    note="FY25 110%, FY26 115.2% (call). FY27E is MODEL-IMPLIED so PBT = H1FY27 actual 3.5 + H2 estimate (Ind AS basis; reported Q1 CR 120.4%). Motor OD loss ratio guided to late-70s.")
put(wm, 8, "Underwriting result", [None] + f("={c}6*(1-{c}7)", cols="CDEFG"))
put(wm, 9, "Investment book (closing)", [None, 19013.13, "=C9*(1+D10)", "=D9*(1+E10)", "=E9*(1+F10)", "=F9*(1+G10)"], note="AR26 p44: investments Rs 19,013.13 Cr.")
put(wm, 10, "Investment book growth (%)", [None, None, 0.025, 0.08, 0.10, 0.10], fmt="0.0%", inp_cols=(2, 3, 4, 5),
    note="Investment book Rs 19,172 Cr Jun-26, Rs 18,937 Cr Sep-26 (filings): flat in H1, so only +2.5% assumed for FY27E.")
put(wm, 11, "Investment income (yield x closing book)", [None, "=C9*Inputs!$B$26"] + f("={c}9*Inputs!$B$26", cols="DEFG"),
    note="FY26A implied (~Rs 1,388 Cr) vs Q1FY27 actual ~Rs 380 Cr/qtr.")
put(wm, 12, "Other / non-technical (calibrated to FY26A PBT)", [None, "=C13-C8-C11", "=C12", "=D12", "=E12", "=F12"],
    note="FY26A residual so that modelled PBT = reported Rs 341.56 Cr; held flat.")
put(wm, 13, "Profit before tax", [650.0, 341.56] + f("={c}8+{c}11+{c}12", cols="DEFG"), bold=True, note="FY25/FY26 Ind AS PBT: AR26 p37, p44.")
put(wm, 14, "Tax", [None, 88.35, "=D13-F26"] + f("={c}13*Inputs!$B$27", cols="EFG"), note="FY27E: tax set so PAT = H1 actual 8 + H2E PBT x (1 - tax).")
put(wm, 15, "PAT", [None, "=C13-C14"] + f("={c}13-{c}14", cols="DEFG"), bold=True, note="FY26A Rs 253.21 Cr ties AOC-1.")
put(wm, 16, "Net worth (closing; no dividend, OCI ignored)", [None, 3154.50, "=D28+E26", "=D16+E15", "=E16+F15", "=F16+G15"], note="Segment capital employed (Q2FY27 filing, Appendix 1): Rs 3,154.50 Cr Mar-26; Rs 3,031.00 Cr Sep-26 (OCI losses on bonds); FY27E = Sep-26 + H2E PAT. AOC-1 net worth Rs 3,234 Cr uses a slightly different basis.")
put(wm, 17, "ROE on average net worth (%)", [None, None] + f("={c}15/AVERAGE({p}16,{c}16)", cols="DEFG"), fmt="0.0%")
put(wm, 18, "CFHL share of PAT (60%)", [None, "=C15*Inputs!$B$10"] + f("={c}15*Inputs!$B$10", cols="DEFG"))
put(wm, 19, "CFHL share of net worth (60%)", [None, "=C16*Inputs!$B$10"] + f("={c}16*Inputs!$B$10", cols="DEFG"))
put(wm, 20, "Dividend to CFHL (assumed nil)", [0, 0, 0, 0, 0, 0], note="No dividend from Chola MS in FY25-26 (AOC-1: proposed dividend nil). Capital is being retained for RBC / IFRS-17.")
sec(wm, 22, "FY27E build: H1 actual (Q2FY27 filing, 6-Nov-2026) + H2 estimate", 7)
for i, h in enumerate(["", "H1FY26A", "H2FY26A", "H1FY27A", "H2FY27E", "FY27E"]):
    c = wm.cell(23, 1 + i, h); c.font = WHITE; c.fill = HDR; c.alignment = Alignment(horizontal="center")
put(wm, 24, "Gross written premium", [4351, "=C4-B24", 4618, "=C24*(1+C25)", "=D24+E24"], fmt="#,##0", inp_cols=(), note="H1FY27 Rs 4,618 Cr (+6%): Q1 2,189 + Q2 2,429 (press release).")
put(wm, 25, "H2FY27E GWP growth (judgement)", [None, None, None, 0.08, None], fmt="0.0%", inp_cols=(3,))
wm["C25"] = 0.08; wm["C25"].number_format = "0.0%"; wm["C25"].font = Font(color="0000FF"); wm["C25"].fill = INP; wm["E25"] = None
put(wm, 26, "PAT", [165, "=C15-B26", 8, "=E27*(1-Inputs!$B$27)", "=D26+E26"], note="H1FY27 PAT Rs 8 Cr = Q1 +128, Q2 -120 (NATCAT + motor OD). H1FY26 165 = 119 + 46.")
put(wm, 27, "PBT (Ind AS insurance segment)", [222.60, None, 3.50, 60.0, "=D27+E27"], inp_cols=(3,), note="H1FY27 segment PBT 3.50 = Q1 172.59 + Q2 -169.09. H2E Rs 60 Cr is a judgement (H2FY26 PAT was ~Rs 88 Cr).")
put(wm, 28, "Capital employed (segment)", [None, 3154.50, 3031.00, None, None], note="Mar-26 and Sep-26.")
wm["A30"] = ("FY27E now rests on two reported halves: H1 PAT Rs 8 Cr and a modest H2 recovery. FY28E+ combined ratios (115.0 / 112.5 / 110.5%) stay judgement inputs: "
             "recovery needs the motor OD loss ratio back toward the late-70s that management guided to on the Q1FY27 call.")
wm["A30"].alignment = Alignment(wrap_text=True)
wm.merge_cells("A30:G32")

# ------------------------------------------------------------------ Parent
wp = sheet("Parent", "CFHL STANDALONE (PARENT-ONLY) - CIC-ND-SI - income, cash and balance sheet", {"I": 80})
yrhdr(wp, 3, "Rs Crore unless stated")
sec(wp, 4, "Profit & loss")
put(wp, 5, "Dividend income - CIFC", [74.58, 74.58] + f("='Chola Fin'!{c}17", cols="DEFG"), note="FY25A-26A: 37.29 Cr sh x Rs 2.00 (reported total dividend 74.88).")
put(wp, 6, "Dividend income - Chola MS", [0, 0] + f("='Chola MS'!{c}20", cols="DEFG"))
put(wp, 7, "Dividend income - others", [0.30, 0.30] + ["=Inputs!$B$22"] * 4)
put(wp, 8, "Interest income on bank deposits", [1.32, 4.91, "=C30*Inputs!$B$20", "=D30*Inputs!$B$20", "=E30*Inputs!$B$20", "=F30*Inputs!$B$20"], note="Yield on opening cash & bank.")
put(wp, 9, "Service income", [10.0, 10.0] + ["=Inputs!$B$21"] * 4)
put(wp, 10, "Total income", f("=SUM({c}5:{c}9)"), bold=True, note="FY25A 86.20 / FY26A 89.79 tie AR26 p111.")
put(wp, 11, "Operating expenses", [3.63, 3.89, "=C11*(1+Inputs!$B$23)", "=D11*(1+Inputs!$B$23)", "=E11*(1+Inputs!$B$23)", "=F11*(1+Inputs!$B$23)"])
put(wp, 12, "Profit before tax", f("={c}10-{c}11")[:2] + f("={c}10-{c}11-{c}18", cols="DEFG"), bold=True)
put(wp, 18, "Finance cost on QIP take-up funding (deducted in PBT)", [0, 0, "=Inputs!$B$29*Inputs!$B$30*0.25", "=Inputs!$B$29*Inputs!$B$30", "=Inputs!$B$29*Inputs!$B$30", "=Inputs!$B$29*Inputs!$B$30"], note="Debt-funded pro-rata subscription to CIFC QIP (Inputs B28:B30). FY27E = ~3 months. No tax shield assumed when PBT is negative.")
put(wp, 13, "Tax", [18.17, 15.49] + f("=MAX(0,{c}12)*Inputs!$B$24", cols="DEFG"))
put(wp, 14, "PAT", f("={c}12-{c}13"), bold=True, note="FY25A 64.40 / FY26A 70.41 tie AR26.")
put(wp, 15, "EPS (Rs, 18.78 Cr sh)", f("={c}14/Inputs!$B$6"), note="FY26A 3.75 as reported.")
put(wp, 16, "Parent PAT excluding subsidiary dividends (contribution to consolidation)", f("={c}14-{c}5-{c}6"))
put(wp, 17, "Dividends from subsidiaries as % of parent total income", f("=({c}5+{c}6)/{c}10"), fmt="0.0%")
sec(wp, 19, "Dividend policy")
put(wp, 20, "CFHL DPS declared for the year (Rs, FV Re 1)", [0.55, 1.30, 1.30, 1.40, 1.50, 1.60], inp_cols=(2, 3, 4, 5), note="FY26: Rs 1.30 recommended (AR26 p16). FY25: Rs 1.30 paid in FY26 (24.41/18.78). FY27E+ = judgement.")
put(wp, 21, "Dividend paid in the year (prior-year final x shares)", [10.33, 24.41, "=C20*Inputs!$B$6", "=D20*Inputs!$B$6", "=E20*Inputs!$B$6", "=F20*Inputs!$B$6"], note="FY25A 10.33 / FY26A 24.41 per statement of changes in equity (AR26 p112).")
put(wp, 22, "Payout (% of parent PAT)", f("={c}20*Inputs!$B$6/{c}14"), fmt="0.0%")
put(wp, 23, "Payout (% of look-through attributable PAT)", [None, "=C20*Inputs!$B$6/'Look-through'!C16"] + f("={c}20*Inputs!$B$6/'Look-through'!{c}16", cols="DEFG"), fmt="0.00%")
put(wp, 24, "Dividend yield on CMP", f("={c}20/Inputs!$B$5"), fmt="0.00%")
sec(wp, 26, "Balance sheet (cost basis for subsidiaries)")
put(wp, 27, "Investments in subsidiaries / JV at cost", [1276.14, 1276.14] + ["=1276.14+Inputs!$B$29"] * 4, note="Note 5 (p120): 1,009.91 + 265.24 + 0.99.")
put(wp, 28, "Strategic FVTOCI investments", [14.58, 17.32, 17.32, 17.32, 17.32, 17.32], note="FY25A: 1,290.72 - 1,276.14 = 14.58.")
put(wp, 29, "Other assets / intangibles", [0.18] * 6)
put(wp, 30, "Cash & bank balances (incl. deposits)", [64.55, 110.57] + ["=C30+D14-D21", "=D30+E14-E21", "=E30+F14-F21", "=F30+G14-G21"], note="Balancing: cash builds by PAT less dividends paid.")
put(wp, 31, "Total assets", f("=SUM({c}27:{c}30)"), bold=True, note="FY25A 1,355.45 / FY26A 1,404.21 tie AR26 p110.")
put(wp, 32, "Liabilities (incl. borrowing for QIP take-up from FY27E)", [4.14, 4.53] + ["=4.53+Inputs!$B$29"] * 4)
put(wp, 33, "Equity", [1351.31, 1399.68, "=C33+D14-D21", "=D33+E14-E21", "=E33+F14-F21", "=F33+G14-G21"], bold=True)
put(wp, 34, "Check (assets - liabilities - equity)", f("={c}31-{c}32-{c}33"), note="Must be ~0.00 (FY25A/FY26A reported balance; forecast by construction).")
put(wp, 35, "Parent equity net of cost of subsidiaries (residual 'standalone' bucket)", f("={c}33-{c}27"), note="Netting rule: investee carrying values are valued in their own SOTP lines, so only this residual enters SOTP value. FY26A Rs 123.5 Cr.")
put(wp, 36, "Of which cash & bank", f("={c}30"))

# ------------------------------------------------------------------ Look-through
wl = sheet("Look-through", "LOOK-THROUGH EARNINGS AND BOOK VALUE - what the consolidated numbers imply", {"I": 80})
yrhdr(wl, 3, "Rs Crore unless stated")
sec(wl, 4, "Attributable PAT bridge")
put(wl, 5, "CIFC standalone PAT", [None] + f("='Chola Fin'!{c}4", cols="CDEFG"))
put(wl, 6, "CFHL stake in CIFC (period-end %)", [None] + f("='Chola Fin'!{c}16", cols="CDEFG"), fmt="0.00%")
put(wl, 7, "CIFC consolidated factor", [None] + ["=Inputs!$B$14"] * 5, fmt="0.0000")
put(wl, 8, "(a) Share of CIFC profit", [None] + f("={c}5*{c}6*{c}7", cols="CDEFG"))
put(wl, 9, "Chola MS PAT (Ind AS)", [None] + f("='Chola MS'!{c}15", cols="CDEFG"))
put(wl, 10, "CFHL stake in Chola MS", [None] + ["=Inputs!$B$10"] * 5, fmt="0.0%")
put(wl, 11, "(b) Share of Chola MS profit", [None] + f("={c}9*{c}10", cols="CDEFG"))
put(wl, 12, "Parent PAT", [None] + f("=Parent!{c}14", cols="CDEFG"))
put(wl, 13, "Less: dividends from subsidiaries (eliminated)", [None] + f("=-(Parent!{c}5+Parent!{c}6)", cols="CDEFG"))
put(wl, 14, "(c) Parent net contribution (tax leakage + service/interest less costs)", [None] + f("={c}12+{c}13", cols="CDEFG"))
put(wl, 15, "(d) Other consolidation adjustments (FY26A balancing; nil forecast)", [None, "=C17-C8-C11-C14", 0, 0, 0, 0], note="FY26A: JV share, goodwill / fair-value effects - small.")
put(wl, 16, "Attributable PAT to CFHL shareholders", [None] + f("={c}8+{c}11+{c}14+{c}15", cols="CDEFG"), bold=True)
put(wl, 17, "Reported attributable PAT (AR26 p176)", [2173.66, 2441.29, None, None, None, None])
put(wl, 18, "Consolidated EPS (Rs)", [None] + f("={c}16/Inputs!$B$6", cols="CDEFG"), bold=True, note="FY26A 130.01 reported.")
put(wl, 19, "EPS growth (%)", [None, None] + f("={c}18/{p}18-1", cols="DEFG"), fmt="0.0%")
put(wl, 20, "Share of attributable profit - CIFC (%)", [None] + f("={c}8/{c}16", cols="CDEFG"), fmt="0.0%")
put(wl, 21, "Share of attributable profit - Chola MS (%)", [None] + f("={c}11/{c}16", cols="CDEFG"), fmt="0.0%")
put(wl, 22, "Cash dividend received from subsidiaries as % of attributable PAT", [None] + f("=-{c}13/{c}16", cols="CDEFG"), fmt="0.0%", note="The cash conversion gap: earnings are 97-99% retained inside the investees.")
sec(wl, 24, "Memo: consolidated PAT incl. non-controlling interest")
put(wl, 25, "CIFC consolidated PAT + Chola MS PAT + parent contribution", [None] + f("={c}5*{c}7+{c}9+{c}14", cols="CDEFG"), note="FY26A reported total profit Rs 5,485.18 Cr; NCI Rs 3,043.89 Cr.")
put(wl, 26, "Implied minority share (%)", [None] + f("=1-{c}16/{c}25", cols="CDEFG"), fmt="0.0%")
sec(wl, 28, "Look-through book value")
put(wl, 29, "CFHL share of CIFC net worth", [None] + f("='Chola Fin'!{c}18", cols="CDEFG"))
put(wl, 30, "CFHL share of Chola MS net worth", [None] + f("='Chola MS'!{c}19", cols="CDEFG"))
put(wl, 31, "Parent net assets excluding subsidiary cost", [None] + f("=Parent!{c}35", cols="CDEFG"))
put(wl, 32, "Look-through book value", [None] + f("=SUM({c}29:{c}31)", cols="CDEFG"), bold=True)
put(wl, 33, "Reported equity attributable to owners (AR26 p174)", [12515.28, 15454.15, None, None, None, None])
put(wl, 34, "Look-through BV vs reported (FY26A)", [None, "=C32/C33-1", None, None, None, None], fmt="0.0%", note="Within ~1% - confirms the stake arithmetic.")
put(wl, 35, "Look-through BVPS (Rs)", [None] + f("={c}32/Inputs!$B$6", cols="CDEFG"))
put(wl, 36, "Look-through RoE (%) on average look-through BV", [None, None] + f("={c}16/AVERAGE({p}32,{c}32)", cols="DEFG"), fmt="0.0%")
sec(wl, 38, "CFHL valuation on look-through numbers (at CMP)")
put(wl, 39, "P/E on attributable EPS (x)", [None] + f("=Inputs!$B$5/{c}18", cols="CDEFG"), fmt="0.0", note="Text in the report uses P/ABV for CIFC; P/E shown here is a table column only.")
put(wl, 40, "P/B on look-through BVPS (x)", [None] + f("=Inputs!$B$5/{c}35", cols="CDEFG"), fmt="0.00")
put(wl, 41, "CIFC P/E at its own CMP (x)", [None] + f("=Inputs!$B$4/'Chola Fin'!{c}8", cols="CDEFG"), fmt="0.0")
put(wl, 42, "CIFC P/B at its own CMP (x)", [None] + f("=Inputs!$B$4/'Chola Fin'!{c}11", cols="CDEFG"), fmt="0.00")
put(wl, 43, "CFHL P/E as % of CIFC P/E", [None] + f("={c}39/{c}41", cols="CDEFG"), fmt="0%")

# ------------------------------------------------------------------ SOTP
wsx = sheet("SOTP", "CFHL SUM-OF-THE-PARTS - SOTP value, holding-company discount and fair value", {"A": 62, "B": 14, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 60})
for i, h in enumerate(["Rs Crore unless stated", "Bear", "Base", "Bull", "At market"]):
    c = wsx.cell(3, 1 + i, h)
    c.font = WHITE; c.fill = HDR; c.alignment = Alignment(horizontal="center" if i else "left")
sec(wsx, 4, "1. Cholamandalam Investment & Finance (43.75%) - listed")
put_s = lambda r, lab, vals, fmt="#,##0.00", bold=False, note=None: (
    wsx.cell(r, 1, lab), [None for _ in []],
    [ (wsx.cell(r, 2 + i, v).__setattr__("number_format", fmt)) for i, v in enumerate(vals) if v is not None],
    [ (wsx.cell(r, 2 + i).__setattr__("font", Font(bold=bold, color=("0000FF" if not (isinstance(v, str) and v.startswith("=")) else "000000")))) for i, v in enumerate(vals) if v is not None],
    (wsx.cell(r, 8, note).__setattr__("font", Font(italic=True, color="7F7F7F", size=9)) if note else None),
    (wsx.cell(r, 1).__setattr__("font", BOLD) if bold else None))
put_s(5, "CIFC FY28E adjusted book value per share (Rs)", ["='Chola Fin'!E9"] * 4)
put_s(6, "Target P/ABV on FY28E ABV (x)", [3.0, "=Inputs!B16", 4.5, "=Inputs!B4/'Chola Fin'!E9"], fmt="0.00", note="Base links to Inputs!B16. Market column = CMP / FY28E ABV (3.3x), i.e. CIFC valued at CMP.")
put_s(7, "CIFC value per share (Rs)", ["=B5*B6", "=C5*C6", "=D5*D6", "=E5*E6"])
put_s(8, "CFHL shares held (Cr)", ["='Chola Fin'!$E$21"] * 3 + ["=Inputs!$B$7"], fmt="#,##0.0000", note="Bear/base/bull: constant 43.75% stake x FY28E shares (incl. QIP). Market column: shares held today.")
put_s(9, "Value of CIFC stake", ["=B7*B8", "=C7*C8", "=D7*D8", "=E7*E8"], bold=True)
sec(wsx, 11, "2. Cholamandalam MS General Insurance (60%) - unlisted")
put_s(12, "Chola MS FY27E net worth", ["='Chola MS'!D16"] * 4)
put_s(13, "Target P/B (x)", [1.0, "=Inputs!B17", 2.8, "=Inputs!B17"], fmt="0.00", note="Market column held at base - no market price exists.")
put_s(14, "Equity value (100%)", ["=B12*B13", "=C12*C13", "=D12*D13", "=E12*E13"])
put_s(15, "CFHL share (60%)", ["=B14*Inputs!$B$10", "=C14*Inputs!$B$10", "=D14*Inputs!$B$10", "=E14*Inputs!$B$10"], bold=True)
sec(wsx, 17, "3. Other holdings and parent residual (netted for investee carrying cost)")
put_s(18, "Cholamandalam MS Risk Services (49.5%) at net worth", ["=Inputs!$B$11"] * 4)
put_s(19, "Strategic FVTOCI investments", ["=Inputs!$B$12"] * 4)
put_s(20, "Parent cash & bank less liabilities (FY26A), less QIP take-up funding", ["=Parent!C30-Parent!C32-Inputs!$B$29"] * 3 + ["=Parent!C30-Parent!C32"], note="Rs 110.57 Cr cash less Rs 4.53 Cr liabilities, less Rs ~2,190 Cr borrowed for the pro-rata QIP take-up (bear/base/bull). Market column excludes it (current shares only).")
put_s(21, "Total other", ["=SUM(B18:B20)", "=SUM(C18:C20)", "=SUM(D18:D20)", "=SUM(E18:E20)"], bold=True)
sec(wsx, 23, "4. SOTP value, discount and fair value")
put_s(24, "SOTP value (net of QIP take-up funding)", ["=B9+B15+B21", "=C9+C15+C21", "=D9+D15+D21", "=E9+E15+E21"], bold=True)
put_s(25, "SOTP value per CFHL share (Rs)", ["=B24/Inputs!$B$6", "=C24/Inputs!$B$6", "=D24/Inputs!$B$6", "=E24/Inputs!$B$6"], bold=True)
put_s(26, "Holding-company discount", [0.60, "=Inputs!B18", 0.40, "=1-Inputs!B5/E25"], fmt="0.0%", note="Market column = discount implied by CMP (CIFC at market, Chola MS at base P/B).")
put_s(27, "Fair value per CFHL share (Rs)", ["=B25*(1-B26)", "=C25*(1-C26)", "=D25*(1-D26)", "=Inputs!B5"], bold=True)
put_s(28, "CMP (Rs)", ["=Inputs!$B$5"] * 4)
put_s(29, "Upside / (downside) to CMP", ["=B27/B28-1", "=C27/C28-1", "=D27/D28-1", None], fmt="0.0%", bold=True)
put_s(30, "Fair value on look-through basis: implied P/E on FY28E attributable EPS (x)", ["=B27/'Look-through'!E18", "=C27/'Look-through'!E18", "=D27/'Look-through'!E18", "=E27/'Look-through'!E18"], fmt="0.0")
put_s(31, "Fair value: implied P/B on FY27E look-through BVPS (x)", ["=B27/'Look-through'!D35", "=C27/'Look-through'!D35", "=D27/'Look-through'!D35", "=E27/'Look-through'!D35"], fmt="0.00")
sec(wsx, 33, "5. Market-implied checks (all at CMP)")
put_s(34, "CFHL market capitalisation", ["=Inputs!B5*Inputs!B6"] * 1)
put_s(35, "Market value of CFHL's CIFC stake (CIFC CMP x shares held)", ["=Inputs!B4*Inputs!B7"])
put_s(36, "CFHL market cap as % of CIFC stake alone", ["=B34/B35"], fmt="0.0%", note="Market ascribes less than this to ALL of CFHL (incl. Chola MS) than to the CIFC stake alone.")
put_s(37, "Implied value of everything other than CIFC (mkt cap - CIFC stake)", ["=B34-B35"], note="Negative = the market is paying nothing for Chola MS and charging a discount on CIFC as well.")
put_s(38, "Discount to SOTP value at market (CIFC at CMP; Chola MS at base)", ["=1-B34/(B35+C15+C21)"], fmt="0.0%", bold=True)
put_s(39, "Discount to CIFC stake alone at market", ["=1-B34/B35"], fmt="0.0%")
sec(wsx, 41, "6. Sensitivity - fair value per CFHL share (Rs): holding discount (down) x CIFC P/ABV on FY28E (across)")
mults = [3.0, 3.4, 3.8, 4.2, 4.6]
discs = [0.30, 0.40, 0.45, 0.50, 0.55, 0.60]
wsx.cell(42, 1, "Discount \\ P/ABV").font = BOLD
for j, m in enumerate(mults):
    c = wsx.cell(42, 2 + j, m); c.number_format = '0.0"x"'; c.font = BOLD; c.fill = SEC
for i, d in enumerate(discs):
    c = wsx.cell(43 + i, 1, d); c.number_format = "0%"; c.font = BOLD; c.alignment = Alignment(horizontal="right")
    for j, m in enumerate(mults):
        col = L(2 + j)
        cell = wsx.cell(43 + i, 2 + j, f"=(('Chola Fin'!$E$9*{col}$42*$C$8+$C$15+$C$21)/Inputs!$B$6)*(1-$A{43+i})")
        cell.number_format = "#,##0"
sec(wsx, 50, "7. Sensitivity - fair value per share (Rs): Chola MS P/B (down) x discount (across), CIFC at base multiple")
wsx.cell(51, 1, "Chola MS P/B \\ Discount").font = BOLD
ds2 = [0.40, 0.45, 0.50, 0.55, 0.60]
for j, d in enumerate(ds2):
    c = wsx.cell(51, 2 + j, d); c.number_format = "0%"; c.font = BOLD; c.fill = SEC
for i, pb in enumerate([0.8, 1.2, 1.8, 2.4, 3.0]):
    c = wsx.cell(52 + i, 1, pb); c.number_format = '0.0"x"'; c.font = BOLD; c.alignment = Alignment(horizontal="right")
    for j in range(len(ds2)):
        col = L(2 + j)
        cell = wsx.cell(52 + i, 2 + j, f"=(($C$9+$A{52+i}*$C$12*Inputs!$B$10+$C$21)/Inputs!$B$6)*(1-{col}$51)")
        cell.number_format = "#,##0"
sec(wsx, 58, "8. SOTP value per share trajectory at base multiples (CIFC at base P/ABV on each year's ABV; Chola MS at base P/B)")
for i, y in enumerate(YEARS[1:]):
    c = wsx.cell(59, 2 + i, y); c.font = WHITE; c.fill = HDR; c.alignment = Alignment(horizontal="center")
wsx.cell(59, 1, "").fill = HDR
traj = [(60, "CIFC stake value", lambda cc: f"='Chola Fin'!{cc}9*Inputs!$B$16*'Chola Fin'!{cc}21"),
        (61, "Chola MS stake value", lambda cc: f"='Chola MS'!{cc}16*Inputs!$B$17*Inputs!$B$10"),
        (62, "Other (cash, JV, strategic)", lambda cc: f"=Parent!{cc}30-Parent!{cc}32+Inputs!$B$11+Inputs!$B$12"),
        (63, "SOTP value", None), (64, "SOTP value per share (Rs)", None), (65, "Fair value per share at base discount (Rs)", None)]
for r, lab, fn in traj:
    wsx.cell(r, 1, lab)
    for i, cc in enumerate("CDEFG"):
        col = 2 + i
        if fn:
            cell = wsx.cell(r, col, fn(cc))
        elif r == 63:
            cell = wsx.cell(r, col, f"=SUM({L(col)}60:{L(col)}62)")
        elif r == 64:
            cell = wsx.cell(r, col, f"={L(col)}63/Inputs!$B$6")
        else:
            cell = wsx.cell(r, col, f"={L(col)}64*(1-Inputs!$B$18)")
        cell.number_format = "#,##0"
for r in (63, 64, 65):
    wsx.cell(r, 1).font = BOLD
wsx.cell(66, 1, "SOTP value per share CAGR FY26A-FY30E").font = BOLD
wsx.cell(66, 6, "=(F64/B64)^(1/4)-1").number_format = "0.0%"
wsx["A67"] = ("Note: FY26A-FY30E columns reuse each year's ABV, so the trajectory shows how SOTP value compounds if the multiples hold; "
              "the valuation date for the fair value in section 4 is a 12-month view on FY28E ABV.")
wsx["A67"].font = Font(italic=True, size=9)

# ------------------------------------------------------------------ Peers
wk = sheet("Holdco Peers", "HOLDING-COMPANY COMPARISON - structure and discount", {"A": 28, "B": 36, "C": 20, "D": 24, "E": 58})
for i, h in enumerate(["Holding company", "Main holdings", "Control", "Observed discount to SOTP value", "Status / comment"]):
    c = wk.cell(3, 1 + i, h); c.font = WHITE; c.fill = HDR
peers = [
    ("Cholamandalam Financial Holdings (CFHL)", "CIFC 43.75% (listed, ~96% of SOTP value); Chola MS 60% (unlisted); small JV/strategic", "De-facto control (Ind AS 110); CIC-ND-SI", "=SOTP!B38", "Computed on SOTP tab at CMPs entered on Inputs (prices not same-day)."),
    ("Bajaj Holdings & Investment", "Bajaj Auto, Bajaj Finserv, Maharashtra Scooters (all listed); plus large investment portfolio", "Promoter-group; stakes ~39-52%", "~25-35% recent; ~49-52% in FY24-25", "From public commentary (blogs/aggregators, not filings) - indicative only; recompute from latest stake values before publishing."),
    ("Tata Investment Corporation", "Listed and unlisted Tata-group and other investments; treasury-style portfolio", "Minority holdings; not controlling", "Not computed", "Peer shown for structure only - discount not verified. Value is a portfolio with realisable (sellable) stakes."),
    ("Jio Financial Services", "Operating NBFC/insurance subs + stakes in JV (BlackRock, Allianz); SOTP model in house", "Controlling holdco and operating", "Not comparable", "Valued on SOTP (see in-house Jio SOTP model); not a pure investment holdco, so a 'holdco discount' is not the right lens."),
    ("Bajaj Finserv", "Bajaj Finance 51%, Bajaj Allianz Gen/Life 74%, Bajaj Housing etc.", "Controlling", "Consolidated; trades on SOTP premium", "Contrast case: holds control AND pays a regular dividend; market pays a premium for group quality. Not a discount comparable."),
]
for r, p in enumerate(peers, start=4):
    for i, v in enumerate(p):
        c = wk.cell(r, 1 + i, v)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if i == 3 and isinstance(v, str) and v.startswith("="):
            c.number_format = "0.0%"
    wk.row_dimensions[r].height = 62
wk["A10"] = "Why CFHL's discount is wider than a typical holdco: (1) ~96% of SOTP value is one listed stock the market can value directly; (2) cash returned is a fixed Rs 74.6 Cr a year (payout ~3% at CIFC, ~35% at CFHL) - an 0.3% yield on market value of the CIFC stake; (3) the promoter group controls CIFC and CFHL's stake sits inside that control, so CFHL minorities get no control premium and cannot sell or steer the block; (4) the second asset (Chola MS) earns almost nothing in FY27E (H1 PAT Rs 8 Cr) and is unlisted."
wk["A10"].alignment = Alignment(wrap_text=True, vertical="top")
wk.merge_cells("A10:E13")

# ------------------------------------------------------------------ Q2FY27 actuals
wq = sheet("Q2FY27 Actuals", "REPORTED Q1/Q2FY27 RESULTS (BSE filings 14-Aug-2026 and 6-Nov-2026) AND TIE-OUT", {"I": 70})
for i, h in enumerate(["Rs Crore unless stated", "Q2FY26", "Q1FY27", "Q2FY27", "H1FY27", "H1FY26"]):
    c = wq.cell(3, 1 + i, h); c.font = WHITE; c.fill = HDR; c.alignment = Alignment(horizontal="center" if i else "left")
def putq(r, label, vals, fmt="#,##0.00", bold=False, note=None):
    wq.cell(r, 1, label)
    if bold: wq.cell(r, 1).font = BOLD
    for i, v_ in enumerate(vals):
        if v_ is None: continue
        c = wq.cell(r, 2 + i, v_); c.number_format = fmt
        c.font = Font(bold=bold, color=("000000" if isinstance(v_, str) and v_.startswith("=") else "0000FF"))
    if note: wq.cell(r, 8, note).font = Font(italic=True, color="7F7F7F", size=9)
sec(wq, 4, "Consolidated (attributable split)", 6)
putq(5, "Consolidated PAT (total)", [1214.27, 1788.99, 1520.11, 3309.10, 2473.81], note="Q2 filing p6 consolidated results.")
putq(6, "  Owners of the company", [549.92, 805.96, 642.57, 1448.53, 1128.42], bold=True, note="Press numbers of Rs 642.57 Cr = attributable PAT; Rs 1,520 Cr = total incl. non-controlling interest. Both right.")
putq(7, "  Non-controlling interest", [664.35, 983.03, 877.54, 1860.57, 1345.39])
putq(8, "Owners' EPS (Rs)", [29.28, 42.92, 34.22, 77.14, 60.09])
sec(wq, 10, "Investees (press release pages)", 6)
putq(11, "CIFC PAT (standalone)", [1155, 1654, 1630, "=C11+D11", "=1136+B11"], fmt="#,##0", note="Q1FY26 Rs 1,136 Cr. H1FY27 3,284 ties the CIFC model.")
putq(12, "CFHL stake in CIFC per press release", [None, 0.4374, 0.4348, None, None], fmt="0.00%")
putq(13, "Chola MS PAT", [46, 128, -120, "=C13+D13", 165], fmt="#,##0", bold=True, note="Q2FY27 post-tax loss Rs 120 Cr: NATCAT events + elevated motor OD claims.")
putq(14, "Chola MS gross written premium", [2278, 2189, 2429, "=C14+D14", 4351], fmt="#,##0")
putq(15, "Chola MS segment PBT (Ind AS)", [61.94, 172.59, -169.09, "=C15+D15", 222.60], note="Appendix 1 segment results (Insurance).")
putq(16, "Chola MS investment book (period-end)", [None, 19172, 18937, None, None], fmt="#,##0")
putq(17, "Chola MS Risk Services PAT (49.5% JV)", [1.45, 0.94, 0.85, "=C17+D17", 2.68], note="Q1FY26 1.23 + Q2FY26 1.45.")
sec(wq, 19, "Standalone parent", 6)
putq(20, "Parent PAT", [27.16, 4.38, 27.89, "=C20+D20", "=2.11+B20"])
putq(21, "Parent dividend income", [26.40, 0, 26.60, "=C21+D21", 26.40], note="Q2 dividend: CIFC final (Rs 0.70 x 37.29 Cr sh = 26.1) plus small others.")
sec(wq, 23, "Tie-out of owners' PAT: share of CIFC + 60% of Chola MS + parent ex-dividend", 6)
putq(24, "(a) Stake x CIFC PAT x consolidated factor", [None, "=C12*C11*Inputs!$B$14", "=D12*D11*Inputs!$B$14", "=C24+D24", None])
putq(25, "(b) 60% x Chola MS PAT", [None, "=Inputs!$B$10*C13", "=Inputs!$B$10*D13", "=C25+D25", None])
putq(26, "(c) Parent PAT less dividend income", [None, "=C20-C21", "=D20-D21", "=C26+D26", None])
putq(27, "Modelled owners' PAT", [None, "=C24+C25+C26", "=D24+D25+D26", "=C27+D27", None], bold=True)
putq(28, "Reported owners' PAT", [None, "=C6", "=D6", "=E6", None])
putq(29, "Difference (other consolidation items)", [None, "=C28-C27", "=D28-D27", "=E28-E27", None], note="Within ~Rs 1-5 Cr a quarter: the stake arithmetic reproduces the reported attributable profit.")
sec(wq, 31, "Balance sheet (consolidated)", 6)
putq(32, "Equity attributable to owners: Mar-26 / Sep-26", [None, 15454.15, "=18.78+17105.57", None, None], note="Q2 filing p7. +Rs 1,670 Cr in H1 (PAT 1,449, plus OCI and CCD conversion at CIFC).")
putq(33, "Non-controlling interest: Mar-26 / Sep-26", [None, 18425.81, "=37911.87-D32", None, None], note="Sep-26 NCI derived from total equity Rs 37,911.87 Cr.")
putq(34, "Chola MS capital employed (segment): Mar-26 / Sep-26", [None, 3154.50, 3031.00, None, None])
sec(wq, 36, "FY27E check against model", 6)
putq(37, "Model FY27E attributable PAT", [None, None, None, "='Look-through'!D16", None], fmt="#,##0")
putq(38, "H1FY27 actual", [None, None, None, "=E6", None], fmt="#,##0")
putq(39, "Implied H2FY27E", [None, None, None, "=E37-E38", None], fmt="#,##0", bold=True)
putq(40, "H2E as multiple of H1 actual", [None, None, None, "=E39/E38", None], fmt="0.00x" if False else '0.00"x"', note="CIFC H2 run-rate (Q2 PAT Rs 1,630 Cr) supports ~1.1x.")

# ------------------------------------------------------------------ Summary
wsm = wb.create_sheet("Summary", 0)
wsm.sheet_view.showGridLines = False
wsm.column_dimensions["A"].width = 52
for c in "BCDEFG":
    wsm.column_dimensions[c].width = 13
wsm["A1"] = "CHOLAMANDALAM FINANCIAL HOLDINGS LTD (NSE: CHOLAHLDNG | BSE: 504973) - HOLDCO MODEL SUMMARY"
wsm["A1"].font = Font(bold=True, size=13, color=NAVY)
wsm["A2"] = ("CIC-ND-SI core investment company: 43.75% of CIFC (consolidated as de-facto-controlled subsidiary), 60% of Chola MS General Insurance (JV with Mitsui Sumitomo), 49.5% of Chola MS Risk Services. "
             "Working model = parent + two investees + look-through bridge + SOTP. Sources and judgement inputs on 'Inputs'.")
wsm["A2"].alignment = Alignment(wrap_text=True, vertical="top")
wsm.merge_cells("A2:G3")
wsm.row_dimensions[2].height = 30
yrhdr(wsm, 5, "Rs Crore unless stated")
sm = [
    (6, "Attributable PAT (look-through)", "='Look-through'!{c}16", "#,##0"),
    (7, "Consolidated EPS (Rs)", "='Look-through'!{c}18", "#,##0.0"),
    (8, "  of which CIFC (%)", "='Look-through'!{c}20", "0%"),
    (9, "  of which Chola MS (%)", "='Look-through'!{c}21", "0%"),
    (10, "CFHL stake in CIFC (%)", "='Chola Fin'!{c}16", "0.0%"),
    (11, "Dividend received from subsidiaries", "=Parent!{c}5+Parent!{c}6", "#,##0.0"),
    (12, "CFHL parent PAT", "=Parent!{c}14", "#,##0.0"),
    (13, "CFHL DPS (Rs)", "=Parent!{c}20", "0.00"),
    (14, "Look-through book value per share (Rs)", "='Look-through'!{c}35", "#,##0"),
    (15, "P/E on look-through EPS at CMP (x)", "='Look-through'!{c}39", "0.0"),
    (16, "P/B on look-through BVPS at CMP (x)", "='Look-through'!{c}40", "0.00"),
]
for r, lab, tpl, fm in sm:
    wsm.cell(r, 1, lab)
    for i, c in enumerate("BCDEFG"):
        if i == 0 and ("Look-through" in tpl or "Chola Fin'!{c}16" in tpl and False):
            if "Look-through" in tpl:
                continue
        cell = wsm.cell(r, 2 + i, tpl.format(c=c))
        cell.number_format = fm
sec(wsm, 18, "Valuation (SOTP tab)")
val = [(19, "CFHL CMP (Rs)", "=Inputs!B5", "#,##0.0"),
       (20, "SOTP value per share - base (Rs)", "=SOTP!C25", "#,##0"),
       (21, "Discount to SOTP value at market", "=SOTP!B38", "0.0%"),
       (22, "Base holding discount assumed", "=Inputs!B18", "0%"),
       (23, "Fair value per share - Bear / Base / Bull (Rs)", "=SOTP!B27", "#,##0"),
       (24, "Upside to CMP - Base", "=SOTP!C29", "0.0%"),
       (25, "CIFC stake as % of base SOTP value", "=SOTP!C9/(SOTP!C24+Inputs!B29)", "0.0%"),
       (26, "Chola MS stake as % of base SOTP value", "=SOTP!C15/(SOTP!C24+Inputs!B29)", "0.0%")]
for r, lab, fm_, nf in val:
    wsm.cell(r, 1, lab)
    c = wsm.cell(r, 2, fm_); c.number_format = nf
wsm["C23"] = "=SOTP!C27"; wsm["D23"] = "=SOTP!D27"
for c in ("C23", "D23"):
    wsm[c].number_format = "#,##0"
wsm["A28"] = ("FY27E-FY30E CIFC numbers are the in-house CIFC model (25-Nov-2026 re-base). Chola MS forecasts are judgement inputs. "
              "Prices are public quotes, not same-day. No rating assigned by the model.")
wsm["A28"].font = Font(italic=True, size=9)

# ------------------------------------------------------------------ Sources
wsr = sheet("Sources", "SOURCES AND PAGE MAP", {"A": 46, "B": 100})
src = [
    ("CFHL Annual Report FY2025-26 (NSE archive PDF, 277 pp)", "Standalone BS p110, P&L p111, SOCE p112, cash flow p113; Note 5 investments p120; AOC-1 p31/44; Consolidated BS p161, P&L p162-163; directors' report p15-16 (dividend Rs 1.30)."),
    ("Standalone FY26A", "Total income 89.79; PAT 70.41; EPS 3.75; equity 1,399.68; investments 1,293.46 (subs at cost 1,276.14)."),
    ("Consolidated FY26A", "Total income 39,575.77; PBT 7,325.92; PAT 5,485.18; attributable 2,441.29; NCI profit 3,043.89; equity attributable 15,454.15; NCI 18,425.81; EPS 130.01."),
    ("CIFC (house model)", "D:\\AI Work\\NBFCs Model\\Cholamandalam Investment & Finance Company Ltd\\Financial Model - Executive Summary r19-32, Ratios r91-98."),
    ("CFHL Q1FY27 earnings call (14-Aug-2026)", "D:\\AI Work\\Con Call Transcript\\Q1FY27 Con Call Transcript - Chola MS: GDPI Rs 1,860 Cr (+2.6%), combined ratio 120.4%, PBT Rs 116 Cr, investments Rs 19,000 Cr, yield 7.31%, solvency 1.93x."),
    ("Prices", "Public quote pages (Chola Securities / Kotak Neo): CFHL Rs 1,400.70 (17-Dec-2026), CIFC Rs 1,729.40 (22-Dec-2026). Not same-day."),
    ("CFHL Q1FY27 / Q2FY27 results (BSE)", "Saved in Source Data: Q1 filed 14-Aug-2026, Q2 filed 6-Nov-2026. Consolidated and standalone results, segment note (Appendix 1), press release with CIFC / Chola MS profits and stakes. Q2 consolidated PAT 1,520.11 total / 642.57 owners; Chola MS H1 PAT Rs 8 Cr (Q1 +128, Q2 -120)."),
]
for i, (a, b) in enumerate(src, start=3):
    wsr.cell(i, 1, a).font = BOLD
    wsr.cell(i, 2, b).alignment = Alignment(wrap_text=True, vertical="top")
    wsr.row_dimensions[i].height = 44

order = ["Summary", "Inputs", "Parent", "Chola Fin", "Chola MS", "Q2FY27 Actuals", "Look-through", "SOTP", "Holdco Peers", "Sources"]
wb._sheets = [wb[n] for n in order]
for ws in wb:
    ws.freeze_panes = "B4" if ws.title not in ("Inputs", "Holdco Peers", "Sources", "SOTP", "Summary") else None
wb.save(OUT)
print("saved", OUT)
