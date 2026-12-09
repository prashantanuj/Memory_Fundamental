# -*- coding: utf-8 -*-
"""
Build Angel One Ltd financial model (Consolidated primary), following the house
CARE-Ratings-style template: P&L / Balance Sheet / Cash Flow / Revenue Model /
Quarterly / Assumptions / Sunidhi (broker one-pager). Unlike the NBFC models,
this is a fee-and-commission broking/fintech platform -- so the Revenue Model
tab is client-base / ADTO / market-share / AUM driven rather than NIM/credit-
cost driven.
"""
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, Color
from openpyxl.utils import get_column_letter

OUT_PATH = r"D:\AI Work\Financial Services Model\Angel One Ltd\Financial Model\Angel One Ltd Financial Model.xlsx"

wb = openpyxl.Workbook()
wb.remove(wb.active)

COLS = ['B','C','D','E','F','G','H','I','J']   # FY21A..FY26A, FY27E..FY29E
YEARS = ['FY21A','FY22A','FY23A','FY24A','FY25A','FY26A','FY27E','FY28E','FY29E']
HIST_COLS = COLS[:6]
FCST_COLS = COLS[6:]

def prevcol(c):
    i = COLS.index(c)
    return COLS[i-1] if i > 0 else None

# ---------------------------------------------------------------- styles ----
BOLD = Font(bold=True)
BOLD_WHITE = Font(bold=True, color="FFFFFF")
ITALIC = Font(italic=True, size=9, color="595959")
TITLE_FONT = Font(bold=True, size=13)
SECTION_FILL = PatternFill("solid", fgColor="1F4E78")
SUBTOTAL_FILL = PatternFill("solid", fgColor="D9E1F2")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(top=THIN, bottom=THIN)

NUM1 = '#,##0.0'
NUM2 = '#,##0.00'
PCT1 = '0.0%'
PCT2 = '0.00%'
RS2 = '0.00'
X2 = '0.00"x"'

def sheet(name):
    return wb.create_sheet(name)

def setc(ws, row, col, value, fmt=None, bold=False, italic=False, fill=None, font_color=None):
    cell = ws[f"{col}{row}"]
    cell.value = value
    if fmt:
        cell.number_format = fmt
    if bold or fill:
        cell.font = Font(bold=bold, color=font_color or ("FFFFFF" if fill else "000000"))
    if italic:
        cell.font = Font(italic=True, size=9, color="595959")
    if fill:
        cell.fill = fill
    return cell

def section(ws, row, label, span_to='J'):
    setc(ws, row, 'A', label, bold=True, fill=SECTION_FILL)
    from openpyxl.utils import column_index_from_string
    for ci in range(column_index_from_string('B'), column_index_from_string(span_to)+1):
        c = ws.cell(row=row, column=ci)
        c.fill = SECTION_FILL

def label(ws, row, text, bold=False, indent=0):
    cell = ws[f"A{row}"]
    cell.value = ("  "*indent) + text
    if bold:
        cell.font = BOLD

def year_header(ws, row=4, cols=COLS, years=YEARS, extra_label_row=2, title="Angel One Ltd"):
    setc(ws, extra_label_row, 'A', title, bold=True)
    ws[f"A{extra_label_row}"].font = TITLE_FONT
    for c, y in zip(cols, years):
        setc(ws, row, c, y, bold=True, fill=SECTION_FILL)
    setc(ws, row, 'A', 'Particulars', bold=True, fill=SECTION_FILL)

def fmt_row(ws, row, cols=COLS, fmt=NUM1):
    for c in cols:
        ws[f"{c}{row}"].number_format = fmt

def growth_formula(ws_name, row, col):
    pc = prevcol(col)
    if pc is None:
        return None
    return f"=+{col}{row}/{pc}{row}-1"

def colwidths(ws, a=48, other=12, n_other=10):
    ws.column_dimensions['A'].width = a
    for c in COLS:
        ws.column_dimensions[c].width = other
    ws.freeze_panes = "B5"

# create sheets in the tab order the user asked for
ws_pl   = sheet("P&L")
ws_bs   = sheet("Balance Sheet")
ws_cf   = sheet("Cash Flow")
ws_rev  = sheet("Revenue Model")
ws_qtr  = sheet("Quarterly")
ws_ass  = sheet("Assumptions")

# ======================================================================
# ASSUMPTIONS SHEET
# ======================================================================
def build_assumptions():
    ws = ws_ass
    year_header(ws, title="Angel One Ltd - Key Modelling Assumptions (Consolidated basis unless noted)")
    colwidths(ws)

    r = 6
    section(ws, r, "REVENUE ASSUMPTIONS"); r += 1
    rows = {}
    def add(rname, fmt=PCT1):
        nonlocal r
        rows[rname] = r
        label(ws, r, rname)
        fmt_row(ws, r, fmt=fmt)
        r += 1

    add("Brokerage income growth % YoY (Standalone)")
    add("Depository (DP) income growth % YoY (Standalone)")
    add("Distribution income growth % YoY (Standalone)")
    add("Other operating income (Rs Cr, Standalone) - held flat", fmt=NUM1)
    add("Consol / Standalone Fees & Commission income uplift factor (x)", fmt='0.000"x"')
    add("Net gain on fair value changes (Rs Cr, Consolidated)", fmt=NUM1)
    r += 1
    add("Client Funding Book (Loans) growth % YoY (Consolidated, period-end)")
    add("Investments growth % YoY (Consolidated)")
    add("Yield on Opening Interest-Earning Assets % (Consolidated)", fmt=PCT2)
    r += 1
    add("Employee benefits expense growth % YoY (Consolidated)")
    add("ESOP expense as % of Employee benefits expense (Consolidated, memo)")
    add("Fees and commission expense (% of Fees & commission income, Consolidated)")
    add("Other expenses growth % YoY (Consolidated)")
    add("Depreciation & amortisation growth % YoY (Consolidated)")
    add("Finance costs (% of opening borrowings, Consolidated)")
    add("Impairment on fin. instruments (bps of average Loans book, Consolidated)", fmt=PCT2)
    add("Effective tax rate %")
    add("Dividend payout ratio (% of Consolidated PAT)")
    r += 1
    section(ws, r, "BALANCE SHEET ASSUMPTIONS"); r += 1
    add("Trade receivables growth % YoY")
    add("Other financial assets growth % YoY")
    add("Property, plant & equipment growth % YoY (capex-driven)")
    add("Right-of-use assets growth % YoY")
    add("Intangible assets growth % YoY")
    add("Other non-financial assets growth % YoY")
    add("Investment property growth % YoY")
    r += 1
    add("Trade payables growth % YoY (client float, tracks activity)")
    add("Debt securities growth % YoY")
    add("Borrowings (other than debt securities) growth % YoY")
    add("Lease liabilities growth % YoY (tracks ROU assets)")
    add("Other financial liabilities growth % YoY")
    add("Provisions growth % YoY (tracks employee cost)")
    add("Other non-financial liabilities growth % YoY")
    add("Equity share capital growth % YoY (ESOP dilution)")
    add("Non-controlling interest growth % YoY")
    r += 1
    section(ws, r, "VALUATION INPUT"); r += 1
    rows["Current Market Price - CMP (Rs)"] = r
    label(ws, r, "Current Market Price - CMP (Rs) [linked to Sunidhi!R14, the master input]")
    fmt_row(ws, r, fmt=RS2)
    r += 1

    # ---- forecast assumption values (H, I, J = FY27E, FY28E, FY29E) ----
    fcst_vals = {
        "Brokerage income growth % YoY (Standalone)": [0.22, 0.16, 0.14],
        "Depository (DP) income growth % YoY (Standalone)": [0.15, 0.12, 0.12],
        "Distribution income growth % YoY (Standalone)": [0.45, 0.35, 0.30],
        "Other operating income (Rs Cr, Standalone) - held flat": [10.0, 10.0, 10.0],
        "Consol / Standalone Fees & Commission income uplift factor (x)": [1.020, 1.020, 1.020],
        "Net gain on fair value changes (Rs Cr, Consolidated)": [20.0, 20.0, 20.0],
        "Client Funding Book (Loans) growth % YoY (Consolidated, period-end)": [0.55, 0.25, 0.20],
        "Investments growth % YoY (Consolidated)": [0.15, 0.15, 0.15],
        "Yield on Opening Interest-Earning Assets % (Consolidated)": [0.110, 0.108, 0.106],
        "Employee benefits expense growth % YoY (Consolidated)": [0.03, 0.12, 0.12],
        "ESOP expense as % of Employee benefits expense (Consolidated, memo)": [0.1575, 0.1575, 0.1575],
        "Fees and commission expense (% of Fees & commission income, Consolidated)": [0.195, 0.190, 0.185],
        "Other expenses growth % YoY (Consolidated)": [0.15, 0.14, 0.13],
        "Depreciation & amortisation growth % YoY (Consolidated)": [0.18, 0.15, 0.15],
        "Finance costs (% of opening borrowings, Consolidated)": [0.120, 0.115, 0.110],
        "Impairment on fin. instruments (bps of average Loans book, Consolidated)": [0.0005, 0.0005, 0.0005],
        "Effective tax rate %": [0.26, 0.26, 0.26],
        "Dividend payout ratio (% of Consolidated PAT)": [0.35, 0.35, 0.35],
        "Trade receivables growth % YoY": [0.20, 0.15, 0.14],
        "Other financial assets growth % YoY": [0.15, 0.15, 0.15],
        "Property, plant & equipment growth % YoY (capex-driven)": [0.20, 0.15, 0.15],
        "Right-of-use assets growth % YoY": [0.20, 0.15, 0.15],
        "Intangible assets growth % YoY": [0.20, 0.15, 0.15],
        "Other non-financial assets growth % YoY": [0.12, 0.12, 0.12],
        "Investment property growth % YoY": [-0.02, -0.02, -0.02],
        "Trade payables growth % YoY (client float, tracks activity)": [0.20, 0.15, 0.14],
        "Debt securities growth % YoY": [0.40, 0.20, 0.15],
        "Borrowings (other than debt securities) growth % YoY": [0.35, 0.20, 0.15],
        "Lease liabilities growth % YoY (tracks ROU assets)": [0.20, 0.15, 0.15],
        "Other financial liabilities growth % YoY": [0.15, 0.12, 0.12],
        "Provisions growth % YoY (tracks employee cost)": [0.10, 0.12, 0.12],
        "Other non-financial liabilities growth % YoY": [0.10, 0.10, 0.10],
        "Equity share capital growth % YoY (ESOP dilution)": [0.01, 0.01, 0.01],
        "Non-controlling interest growth % YoY": [0.20, 0.15, 0.15],
        "Current Market Price - CMP (Rs)": [None, None, None],
    }
    for name, vals in fcst_vals.items():
        rr = rows[name]
        for c, v in zip(FCST_COLS, vals):
            if v is not None:
                ws[f"{c}{rr}"] = v
    return rows

ASS_ROWS = build_assumptions()
print("Assumptions sheet built")

A = "Assumptions"
def ar(name):
    return ASS_ROWS[name]

# ======================================================================
# BALANCE SHEET (CONSOLIDATED)
# ======================================================================
BS = {}
def build_balance_sheet():
    ws = ws_bs
    year_header(ws, title="Angel One Ltd - Consolidated Balance Sheet (Rs Crore)")
    colwidths(ws)

    r = 6
    section(ws, r, "ASSETS"); r += 1
    def rowdef(name, r_):
        BS[name] = r_
        label(ws, r_, name)

    rowdef("Cash and cash equivalents", r); r += 1
    rowdef("Bank balance other than cash", r); r += 1
    rowdef("Trade receivables", r); r += 1
    rowdef("Loans (Client Funding / MTF book)", r); r += 1
    rowdef("Loans YoY growth %", r); r += 1
    rowdef("Investments", r); r += 1
    rowdef("Other financial assets", r); r += 1
    rowdef("Current tax assets (net)", r); r += 1
    rowdef("Deferred tax assets (net)", r); r += 1
    rowdef("Investment property", r); r += 1
    rowdef("Property, plant & equipment", r); r += 1
    rowdef("Right-of-use assets", r); r += 1
    rowdef("Capital work-in-progress", r); r += 1
    rowdef("Intangible assets under development", r); r += 1
    rowdef("Intangible assets", r); r += 1
    rowdef("Other non-financial assets", r); r += 1
    r += 1
    rowdef("TOTAL ASSETS", r); r += 1
    r += 1
    section(ws, r, "LIABILITIES & EQUITY"); r += 1
    rowdef("Trade payables", r); r += 1
    rowdef("Debt securities", r); r += 1
    rowdef("Borrowings (other than debt securities)", r); r += 1
    rowdef("Lease liabilities", r); r += 1
    rowdef("Other financial liabilities", r); r += 1
    rowdef("Current tax liabilities (net)", r); r += 1
    rowdef("Provisions", r); r += 1
    rowdef("Deferred tax liabilities (net)", r); r += 1
    rowdef("Other non-financial liabilities", r); r += 1
    rowdef("Equity share capital", r); r += 1
    rowdef("Other equity", r); r += 1
    rowdef("Non-controlling interest", r); r += 1
    r += 1
    rowdef("TOTAL LIABILITIES & EQUITY", r); r += 1
    r += 1
    rowdef("Check (Total Assets - Total Liab. & Equity)", r); r += 1
    r += 1
    rowdef("Number of shares (Cr, Re1 face-value-equivalent)", r); r += 1
    rowdef("Net worth (Equity share capital + Other equity)", r); r += 1
    rowdef("Book value per share (Rs)", r); r += 1

    # -------- historical hardcodes (Rs Crore, consolidated) Section 5 --------
    hist = {
        "Cash and cash equivalents":            [82.04, 422.11, 133.06, 1042.98, 759.22, 162.36],
        "Bank balance other than cash":          [1795.40, 4452.85, 5358.02, 8801.31, 11045.20, 16398.13],
        "Trade receivables":                     [227.69, 565.32, 374.18, 486.95, 299.59, 434.45],
        "Loans (Client Funding / MTF book)":     [1128.49, 1357.50, 1005.19, 1484.12, 3698.78, 5128.07],
        "Investments":                           [5.54, 18.65, 109.47, 0.00, 201.59, 257.36],
        "Other financial assets":                [1428.93, 194.89, 186.20, 850.96, 198.50, 819.83],
        "Current tax assets (net)":               [1.48, 2.14, 1.68, 7.28, 8.51, 7.26],
        "Deferred tax assets (net)":               [4.70, 1.85, 0.0, 0.0, 0.0, 0.0],
        "Investment property":                    [3.39, 3.34, 3.28, 3.22, 3.16, 3.10],
        "Property, plant & equipment":            [100.44, 140.21, 146.35, 350.73, 420.43, 376.84],
        "Right-of-use assets":                    [5.52, 1.72, 3.79, 5.55, 29.98, 70.60],
        "Capital work-in-progress":               [0.0, 0.0, 61.52, 0.0, 0.0, 0.64],
        "Intangible assets under development":    [0.18, 12.00, 0.11, 0.60, 3.87, 9.05],
        "Intangible assets":                      [5.47, 6.56, 33.12, 49.27, 45.53, 54.41],
        "Other non-financial assets":             [24.53, 40.81, 61.70, 170.76, 174.27, 181.70],
        "Trade payables":                         [2276.43, 4066.81, 4071.51, 7196.98, 7317.71, 9170.29],
        "Debt securities":                        [0.0, 24.57, 27.83, 133.06, 874.33, 2952.81],
        "Borrowings (other than debt securities)": [1171.47, 1233.16, 756.12, 2402.28, 2508.51, 4926.25],
        "Lease liabilities":                      [0.0, 0.0, 3.90, 5.78, 30.91, 72.35],
        "Other financial liabilities":            [179.71, 253.39, 387.20, 400.54, 404.82, 500.91],
        "Current tax liabilities (net)":          [12.05, 0.99, 7.63, 0.19, 0.00, 11.93],
        "Provisions":                             [9.10, 12.10, 16.34, 22.59, 39.27, 51.15],
        "Deferred tax liabilities (net)":         [0.0, 0.0, 3.91, 16.01, 25.57, 25.11],
        "Other non-financial liabilities":        [34.08, 44.54, 41.67, 37.70, 48.39, 44.07],
        "Equity share capital":                   [81.83, 82.86, 83.42, 84.01, 90.29, 91.09],
        "Other equity":                           [1049.17, 1501.52, 2078.14, 2954.59, 5531.10, 6026.70],
        "Non-controlling interest":               [0.0, 0.0, 0.0, 0.0, 17.70, 31.14],
    }
    for name, vals in hist.items():
        rr = BS[name]
        for c, v in zip(HIST_COLS, vals):
            ws[f"{c}{rr}"] = v
        fmt_row(ws, rr, cols=HIST_COLS, fmt=NUM2)

    # -------- historical subtotal / check formulas (all columns incl. forecast) --------
    asset_rows = ["Cash and cash equivalents","Bank balance other than cash","Trade receivables",
        "Loans (Client Funding / MTF book)","Investments","Other financial assets",
        "Current tax assets (net)","Deferred tax assets (net)","Investment property",
        "Property, plant & equipment","Right-of-use assets","Capital work-in-progress",
        "Intangible assets under development","Intangible assets","Other non-financial assets"]
    liab_rows = ["Trade payables","Debt securities","Borrowings (other than debt securities)",
        "Lease liabilities","Other financial liabilities","Current tax liabilities (net)",
        "Provisions","Deferred tax liabilities (net)","Other non-financial liabilities",
        "Equity share capital","Other equity","Non-controlling interest"]

    for c in COLS:
        ta_terms = "+".join(f"{c}{BS[n]}" for n in asset_rows)
        ws[f"{c}{BS['TOTAL ASSETS']}"] = f"=+{ta_terms}"
        tl_terms = "+".join(f"{c}{BS[n]}" for n in liab_rows)
        ws[f"{c}{BS['TOTAL LIABILITIES & EQUITY']}"] = f"=+{tl_terms}"
        ws[f"{c}{BS['Check (Total Assets - Total Liab. & Equity)']}"] = (
            f"=+{c}{BS['TOTAL ASSETS']}-{c}{BS['TOTAL LIABILITIES & EQUITY']}")
        ws[f"{c}{BS['Number of shares (Cr, Re1 face-value-equivalent)']}"] = f"=+{c}{BS['Equity share capital']}/1"
        ws[f"{c}{BS['Net worth (Equity share capital + Other equity)']}"] = (
            f"=+{c}{BS['Equity share capital']}+{c}{BS['Other equity']}")
        ws[f"{c}{BS['Book value per share (Rs)']}"] = (
            f"=+{c}{BS['Net worth (Equity share capital + Other equity)']}/"
            f"{c}{BS['Number of shares (Cr, Re1 face-value-equivalent)']}")
        pc = prevcol(c)
        if pc:
            ws[f"{c}{BS['Loans YoY growth %']}"] = f"=+{c}{BS['Loans (Client Funding / MTF book)']}/{pc}{BS['Loans (Client Funding / MTF book)']}-1"

    for rr in [BS['TOTAL ASSETS'], BS['TOTAL LIABILITIES & EQUITY'], BS['Net worth (Equity share capital + Other equity)']]:
        fmt_row(ws, rr, fmt=NUM2)
        ws[f"A{rr}"].font = BOLD
    fmt_row(ws, BS['Check (Total Assets - Total Liab. & Equity)'], fmt=NUM2)
    fmt_row(ws, BS['Loans YoY growth %'], fmt=PCT1)
    fmt_row(ws, BS['Number of shares (Cr, Re1 face-value-equivalent)'], fmt=NUM2)
    fmt_row(ws, BS['Book value per share (Rs)'], fmt=RS2)

    # -------- forecast formulas (H, I, J) for independently-grown lines --------
    growth_map = {
        "Trade receivables": "Trade receivables growth % YoY",
        "Loans (Client Funding / MTF book)": "Client Funding Book (Loans) growth % YoY (Consolidated, period-end)",
        "Investments": "Investments growth % YoY (Consolidated)",
        "Other financial assets": "Other financial assets growth % YoY",
        "Investment property": "Investment property growth % YoY",
        "Property, plant & equipment": "Property, plant & equipment growth % YoY (capex-driven)",
        "Right-of-use assets": "Right-of-use assets growth % YoY",
        "Intangible assets": "Intangible assets growth % YoY",
        "Other non-financial assets": "Other non-financial assets growth % YoY",
        "Trade payables": "Trade payables growth % YoY (client float, tracks activity)",
        "Debt securities": "Debt securities growth % YoY",
        "Borrowings (other than debt securities)": "Borrowings (other than debt securities) growth % YoY",
        "Lease liabilities": "Lease liabilities growth % YoY (tracks ROU assets)",
        "Other financial liabilities": "Other financial liabilities growth % YoY",
        "Provisions": "Provisions growth % YoY (tracks employee cost)",
        "Other non-financial liabilities": "Other non-financial liabilities growth % YoY",
        "Equity share capital": "Equity share capital growth % YoY (ESOP dilution)",
        "Non-controlling interest": "Non-controlling interest growth % YoY",
    }
    for bs_name, ass_name in growth_map.items():
        rr = BS[bs_name]
        arow = ar(ass_name)
        for c in FCST_COLS:
            pc = prevcol(c)
            ws[f"{c}{rr}"] = f"=+{pc}{rr}*(1+{A}!{c}{arow})"
        fmt_row(ws, rr, cols=FCST_COLS, fmt=NUM2)

    # flat / held items for forecast
    for name in ["Current tax assets (net)", "Deferred tax assets (net)", "Current tax liabilities (net)",
                 "Deferred tax liabilities (net)"]:
        rr = BS[name]
        for c in FCST_COLS:
            pc = prevcol(c)
            ws[f"{c}{rr}"] = f"=+{pc}{rr}"
        fmt_row(ws, rr, cols=FCST_COLS, fmt=NUM2)

    # CWIP / intangible-under-dev: hold flat at last actual
    for name in ["Capital work-in-progress", "Intangible assets under development"]:
        rr = BS[name]
        for c in FCST_COLS:
            pc = prevcol(c)
            ws[f"{c}{rr}"] = f"=+{pc}{rr}"
        fmt_row(ws, rr, cols=FCST_COLS, fmt=NUM2)

    # Other equity roll-forward: prior + PAT(consol) - dividend paid + OCI  [P&L rows wired later]
    # Cash and cash equivalents forecast: linked to Cash Flow closing cash [wired later]
    # Bank balance other than cash forecast: PLUG [wired later, needs TOTAL L&E which is above]

build_balance_sheet()
print("Balance Sheet skeleton + most forecast formulas built")

# ======================================================================
# REVENUE MODEL (owns the revenue build; P&L links to it)
# ======================================================================
REV = {}
def build_revenue_model():
    ws = ws_rev
    year_header(ws, title="Angel One Ltd - Revenue Model (Client / ADTO / Market-Share driven, not NIM/credit-cost driven)")
    colwidths(ws)

    r = 6
    section(ws, r, "A. STANDALONE FEES & COMMISSION INCOME BUILD"); r += 1
    def rowdef(name, r_):
        REV[name] = r_
        label(ws, r_, name)

    rowdef("Brokerage (Standalone)", r); r += 1
    rowdef("Brokerage YoY growth %", r); r += 1
    rowdef("Income from depository operations (Standalone)", r); r += 1
    rowdef("Depository income YoY growth %", r); r += 1
    rowdef("Income from distribution operations (Standalone)", r); r += 1
    rowdef("Distribution income YoY growth %", r); r += 1
    rowdef("Other operating income (Standalone)", r); r += 1
    rowdef("Total Fees & Commission Income - Standalone", r); r += 1
    rowdef("Standalone F&C income YoY growth %", r); r += 1
    rowdef("Mix % - Brokerage", r); r += 1
    rowdef("Mix % - Depository", r); r += 1
    rowdef("Mix % - Distribution", r); r += 1
    rowdef("Mix % - Other", r); r += 1
    r += 1
    section(ws, r, "B. CONSOLIDATION BRIDGE"); r += 1
    rowdef("Total Fees & Commission Income - Consolidated", r); r += 1
    rowdef("Consol / Standalone uplift factor (x)", r); r += 1
    r += 1
    section(ws, r, "C. NET GAIN ON FAIR VALUE CHANGES (CONSOLIDATED)"); r += 1
    rowdef("Net gain on fair value changes", r); r += 1
    r += 1
    section(ws, r, "D. CLIENT FUNDING BOOK (MTF) & INTEREST INCOME (CONSOLIDATED)"); r += 1
    rowdef("Loans - period end (link: Balance Sheet)", r); r += 1
    rowdef("Loans YoY growth %", r); r += 1
    rowdef("Investments (link: Balance Sheet)", r); r += 1
    rowdef("Bank balance other than cash (link: Balance Sheet)", r); r += 1
    rowdef("Total Interest-Earning Assets - period end", r); r += 1
    rowdef("Total Interest-Earning Assets - opening (prior year closing)", r); r += 1
    rowdef("Interest income", r); r += 1
    rowdef("Yield on Opening Interest-Earning Assets %", r); r += 1
    r += 1
    section(ws, r, "E. TOTAL REVENUE FROM OPERATIONS RECONCILIATION (CONSOLIDATED)"); r += 1
    rowdef("Interest income (= D above)", r); r += 1
    rowdef("Fees and commission income (= B above)", r); r += 1
    rowdef("Net gain on fair value changes (= C above)", r); r += 1
    rowdef("Total revenue from operations (ties to P&L)", r); r += 1
    # NOTE: operating KPIs (client base, market share, ADTO, MTF book, AUM, EBDAT margin) are
    # QUARTERLY data and live exclusively on the Quarterly tab -- not duplicated here, since this
    # tab's columns are annual (FY21A-FY29E). See Quarterly!"OPERATING KPI TREND" section.

    # -------- historical standalone F&C build (Section 7a) --------
    hist = {
        "Brokerage (Standalone)":                         [906.54, 1573.63, 2080.51, 2916.96, 3304.30, 3078.42],
        "Income from depository operations (Standalone)": [88.88, 126.36, 100.09, 156.58, 232.04, 192.78],
        "Income from distribution operations (Standalone)": [10.23, 25.11, 22.86, 28.91, 69.92, 137.75],
        "Other operating income (Standalone)":            [66.89, 163.72, 264.11, 361.29, 232.11, 9.66],
    }
    for name, vals in hist.items():
        rr = REV[name]
        for c, v in zip(HIST_COLS, vals):
            ws[f"{c}{rr}"] = v
        fmt_row(ws, rr, cols=HIST_COLS, fmt=NUM2)

    for c in COLS:
        ws[f"{c}{REV['Total Fees & Commission Income - Standalone']}"] = (
            f"=+{c}{REV['Brokerage (Standalone)']}+{c}{REV['Income from depository operations (Standalone)']}"
            f"+{c}{REV['Income from distribution operations (Standalone)']}+{c}{REV['Other operating income (Standalone)']}")
        for numname, pctname in [
            ("Brokerage (Standalone)", "Brokerage YoY growth %"),
            ("Income from depository operations (Standalone)", "Depository income YoY growth %"),
            ("Income from distribution operations (Standalone)", "Distribution income YoY growth %"),
            ("Total Fees & Commission Income - Standalone", "Standalone F&C income YoY growth %"),
        ]:
            pc = prevcol(c)
            if pc:
                ws[f"{c}{REV[pctname]}"] = f"=+{c}{REV[numname]}/{pc}{REV[numname]}-1"
        for numname, mixname in [
            ("Brokerage (Standalone)", "Mix % - Brokerage"),
            ("Income from depository operations (Standalone)", "Mix % - Depository"),
            ("Income from distribution operations (Standalone)", "Mix % - Distribution"),
            ("Other operating income (Standalone)", "Mix % - Other"),
        ]:
            ws[f"{c}{REV[mixname]}"] = f"=+{c}{REV[numname]}/{c}{REV['Total Fees & Commission Income - Standalone']}"

    fmt_row(ws, REV['Total Fees & Commission Income - Standalone'], fmt=NUM2)
    ws[f"A{REV['Total Fees & Commission Income - Standalone']}"].font = BOLD
    for k in ["Brokerage YoY growth %","Depository income YoY growth %","Distribution income YoY growth %",
              "Standalone F&C income YoY growth %","Mix % - Brokerage","Mix % - Depository",
              "Mix % - Distribution","Mix % - Other"]:
        fmt_row(ws, REV[k], fmt=PCT1)

    # forecast standalone sub-lines via Assumptions growth
    fcst_growth_map = {
        "Brokerage (Standalone)": "Brokerage income growth % YoY (Standalone)",
        "Income from depository operations (Standalone)": "Depository (DP) income growth % YoY (Standalone)",
        "Income from distribution operations (Standalone)": "Distribution income growth % YoY (Standalone)",
    }
    for name, aname in fcst_growth_map.items():
        rr = REV[name]
        arow = ar(aname)
        for c in FCST_COLS:
            pc = prevcol(c)
            ws[f"{c}{rr}"] = f"=+{pc}{rr}*(1+{A}!{c}{arow})"
        fmt_row(ws, rr, cols=FCST_COLS, fmt=NUM2)
    # Other operating income forecast: held flat per Assumptions (Rs Cr absolute)
    rr = REV["Other operating income (Standalone)"]
    arow = ar("Other operating income (Rs Cr, Standalone) - held flat")
    for c in FCST_COLS:
        ws[f"{c}{rr}"] = f"=+{A}!{c}{arow}"
    fmt_row(ws, rr, cols=FCST_COLS, fmt=NUM2)

    # -------- consolidation bridge --------
    consol_fc_hist = [1077.82, 1896.07, 2476.02, 3479.19, 3873.94, 3484.16]
    rr = REV["Total Fees & Commission Income - Consolidated"]
    for c, v in zip(HIST_COLS, consol_fc_hist):
        ws[f"{c}{rr}"] = v
    fmt_row(ws, rr, cols=HIST_COLS, fmt=NUM2)
    ws[f"A{rr}"].font = BOLD
    upliftrow = REV["Consol / Standalone uplift factor (x)"]
    for c in HIST_COLS:
        ws[f"{c}{upliftrow}"] = f"=+{c}{rr}/{c}{REV['Total Fees & Commission Income - Standalone']}"
    fmt_row(ws, upliftrow, fmt='0.000"x"')
    for c in FCST_COLS:
        arow = ar("Consol / Standalone Fees & Commission income uplift factor (x)")
        ws[f"{c}{upliftrow}"] = f"=+{A}!{c}{arow}"
        ws[f"{c}{rr}"] = f"=+{c}{REV['Total Fees & Commission Income - Standalone']}*{c}{upliftrow}"
    fmt_row(ws, rr, cols=FCST_COLS, fmt=NUM2)

    # -------- net gain on FV changes (consolidated) --------
    fvrow = REV["Net gain on fair value changes"]
    fv_hist = [8.92, 29.71, 6.06, 6.61, 23.49, 20.75]
    for c, v in zip(HIST_COLS, fv_hist):
        ws[f"{c}{fvrow}"] = v
    fmt_row(ws, fvrow, cols=HIST_COLS, fmt=NUM2)
    for c in FCST_COLS:
        arow = ar("Net gain on fair value changes (Rs Cr, Consolidated)")
        ws[f"{c}{fvrow}"] = f"=+{A}!{c}{arow}"
    fmt_row(ws, fvrow, cols=FCST_COLS, fmt=NUM2)

    # -------- client funding book & yield (links to Balance Sheet) --------
    for c in COLS:
        ws[f"{c}{REV['Loans - period end (link: Balance Sheet)']}"] = f"=+'Balance Sheet'!{c}{BS['Loans (Client Funding / MTF book)']}"
        ws[f"{c}{REV['Investments (link: Balance Sheet)']}"] = f"=+'Balance Sheet'!{c}{BS['Investments']}"
        ws[f"{c}{REV['Bank balance other than cash (link: Balance Sheet)']}"] = f"=+'Balance Sheet'!{c}{BS['Bank balance other than cash']}"
        ws[f"{c}{REV['Total Interest-Earning Assets - period end']}"] = (
            f"=+{c}{REV['Loans - period end (link: Balance Sheet)']}+{c}{REV['Investments (link: Balance Sheet)']}"
            f"+{c}{REV['Bank balance other than cash (link: Balance Sheet)']}")
        pc = prevcol(c)
        if pc:
            ws[f"{c}{REV['Total Interest-Earning Assets - opening (prior year closing)']}"] = f"=+{pc}{REV['Total Interest-Earning Assets - period end']}"
            ws[f"{c}{REV['Loans YoY growth %']}"] = f"=+{c}{REV['Loans - period end (link: Balance Sheet)']}/{pc}{REV['Loans - period end (link: Balance Sheet)']}-1"

    fmt_row(ws, REV['Loans - period end (link: Balance Sheet)'], fmt=NUM2)
    fmt_row(ws, REV['Investments (link: Balance Sheet)'], fmt=NUM2)
    fmt_row(ws, REV['Bank balance other than cash (link: Balance Sheet)'], fmt=NUM2)
    fmt_row(ws, REV['Total Interest-Earning Assets - period end'], fmt=NUM2)
    fmt_row(ws, REV['Total Interest-Earning Assets - opening (prior year closing)'], fmt=NUM2)
    fmt_row(ws, REV['Loans YoY growth %'], fmt=PCT1)

    intinc_row = REV["Interest income"]
    intinc_hist = [176.94, 332.82, 519.50, 785.88, 1340.95, 1631.70]
    for c, v in zip(HIST_COLS, intinc_hist):
        ws[f"{c}{intinc_row}"] = v
    fmt_row(ws, intinc_row, cols=HIST_COLS, fmt=NUM2)
    ws[f"A{intinc_row}"].font = BOLD
    for c in COLS:
        pc = prevcol(c)
        if pc:
            ws[f"{c}{REV['Yield on Opening Interest-Earning Assets %']}"] = (
                f"=+{c}{intinc_row}/{c}{REV['Total Interest-Earning Assets - opening (prior year closing)']}")
    fmt_row(ws, REV['Yield on Opening Interest-Earning Assets %'], fmt=PCT2)
    for c in FCST_COLS:
        arow = ar("Yield on Opening Interest-Earning Assets % (Consolidated)")
        ws[f"{c}{intinc_row}"] = f"=+{c}{REV['Total Interest-Earning Assets - opening (prior year closing)']}*{A}!{c}{arow}"
    fmt_row(ws, intinc_row, cols=FCST_COLS, fmt=NUM2)

    # -------- total revenue reconciliation --------
    for c in COLS:
        ws[f"{c}{REV['Interest income (= D above)']}"] = f"=+{c}{intinc_row}"
        ws[f"{c}{REV['Fees and commission income (= B above)']}"] = f"=+{c}{REV['Total Fees & Commission Income - Consolidated']}"
        ws[f"{c}{REV['Net gain on fair value changes (= C above)']}"] = f"=+{c}{fvrow}"
        ws[f"{c}{REV['Total revenue from operations (ties to P&L)']}"] = (
            f"=+{c}{REV['Interest income (= D above)']}+{c}{REV['Fees and commission income (= B above)']}"
            f"+{c}{REV['Net gain on fair value changes (= C above)']}")
    for k in ["Interest income (= D above)","Fees and commission income (= B above)",
              "Net gain on fair value changes (= C above)","Total revenue from operations (ties to P&L)"]:
        fmt_row(ws, REV[k])
    ws[f"A{REV['Total revenue from operations (ties to P&L)']}"].font = BOLD

build_revenue_model()
print("Revenue Model sheet built")

# ======================================================================
# P&L (CONSOLIDATED)
# ======================================================================
PL = {}
def build_pl():
    ws = ws_pl
    year_header(ws, title="Angel One Ltd - Consolidated Statement of Profit & Loss (Rs Crore)")
    colwidths(ws)

    r = 6
    def rowdef(name, r_):
        PL[name] = r_
        label(ws, r_, name)

    section(ws, r, "REVENUE"); r += 1
    rowdef("Interest income", r); r += 1
    rowdef("Fees and commission income", r); r += 1
    rowdef("Net gain on fair value changes", r); r += 1
    rowdef("Total revenue from operations", r); r += 1
    rowdef("Total revenue YoY growth %", r); r += 1
    rowdef("Other income", r); r += 1
    rowdef("Total income", r); r += 1
    r += 1
    section(ws, r, "EXPENSES"); r += 1
    rowdef("Finance costs", r); r += 1
    rowdef("Fees and commission expense", r); r += 1
    rowdef("Impairment on financial instruments", r); r += 1
    rowdef("Employee benefits expenses", r); r += 1
    rowdef("Depreciation, amortisation & impairment", r); r += 1
    rowdef("Other expenses", r); r += 1
    rowdef("Total expenses", r); r += 1
    rowdef("Total expenses YoY growth %", r); r += 1
    r += 1
    section(ws, r, "PROFITABILITY"); r += 1
    rowdef("EBITDA (memo)", r); r += 1
    rowdef("EBITDA margin %", r); r += 1
    rowdef("EBIT (memo)", r); r += 1
    rowdef("Profit before share of associate & tax", r); r += 1
    rowdef("Share of profit/(loss) of associate", r); r += 1
    rowdef("Profit before tax", r); r += 1
    rowdef("Current tax", r); r += 1
    rowdef("Deferred tax", r); r += 1
    rowdef("Tax for earlier years", r); r += 1
    rowdef("Total income tax expense", r); r += 1
    rowdef("Effective tax rate %", r); r += 1
    rowdef("Profit for the year (PAT)", r); r += 1
    rowdef("PAT margin %", r); r += 1
    rowdef("PAT YoY growth %", r); r += 1
    rowdef("Other comprehensive income (net of tax)", r); r += 1
    rowdef("Total comprehensive income", r); r += 1
    r += 1
    section(ws, r, "EBDAT (COMPANY'S NON-GAAP OPERATING METRIC)"); r += 1
    rowdef("Net Total Income (Revenue - F&C expense - Finance costs)", r); r += 1
    rowdef("EBDAT (Net Total Income - Employee cost - Other expenses)", r); r += 1
    rowdef("EBDAT margin %", r); r += 1
    r += 1
    section(ws, r, "PER SHARE DATA"); r += 1
    rowdef("Equity share capital (Rs Cr, link: Balance Sheet)", r); r += 1
    rowdef("Shares outstanding (Cr, Re1 face-value-equivalent)", r); r += 1
    rowdef("Face value (Rs)", r); r += 1
    rowdef("Basic EPS (Rs)", r); r += 1
    rowdef("Dividend paid (Rs Cr, cash basis)", r); r += 1
    rowdef("Dividend payout ratio %", r); r += 1
    rowdef("DPS (Rs)", r); r += 1
    r += 1
    section(ws, r, "BALANCE SHEET LINKED RATIOS"); r += 1
    rowdef("Net worth (Rs Cr, link: Balance Sheet)", r); r += 1
    rowdef("Book value per share (Rs, link: Balance Sheet)", r); r += 1
    rowdef("Return on Equity % (PAT / avg Net worth)", r); r += 1
    rowdef("Return on Assets % (PAT / avg Total assets)", r); r += 1
    r += 1
    section(ws, r, "VALUATION"); r += 1
    rowdef("CMP (Rs, link: Assumptions)", r); r += 1
    rowdef("P/E (x)", r); r += 1
    rowdef("P/BV (x)", r); r += 1
    rowdef("Market Cap (Rs Cr)", r); r += 1
    r += 1
    section(ws, r, "STANDALONE MEMO (management's primary guided operating metric)"); r += 1
    rowdef("Standalone Total revenue from operations", r); r += 1
    rowdef("Standalone PAT", r); r += 1
    rowdef("Standalone EBDAT margin %", r); r += 1
    rowdef("Consolidated PAT as % of Standalone PAT", r); r += 1

    # ---------------- historical hardcodes, consolidated (Section 4) ----------------
    hist = {
        "Interest income":                          [176.94, 332.82, 519.50, 785.88, 1340.95, 1631.70],
        "Net gain on fair value changes":            [8.92, 29.71, 6.06, 6.61, 23.49, 20.75],
        "Other income":                              [35.30, 46.47, 19.53, 8.10, 9.29, 15.63],
        "Finance costs":                             [38.93, 72.15, 90.28, 135.94, 294.80, 436.75],
        "Fees and commission expense":               [362.98, 550.24, 640.67, 810.70, 824.64, 720.24],
        "Impairment on financial instruments":       [34.60, 11.53, 3.61, 8.86, 2.46, 3.12],
        "Employee benefits expenses":                [171.84, 280.90, 397.90, 556.46, 855.20, 1067.05],
        "Depreciation, amortisation & impairment":   [18.36, 18.64, 30.26, 49.93, 103.42, 125.00],
        "Other expenses":                            [261.09, 534.90, 666.58, 1204.16, 1575.19, 1528.20],
        "Share of profit/(loss) of associate":       [0.0, 0.0, 0.0, 0.0, 0.0, -0.13],
        "Current tax":                               [104.18, 208.41, 295.60, 376.05, 409.05, 357.83],
        "Deferred tax":                              [0.39, 2.56, 6.30, 12.76, 10.83, 0.11],
        "Tax for earlier years":                     [8.54, 0.68, -0.27, -0.68, -0.01, -1.28],
        "Other comprehensive income (net of tax)":   [-1.25, -1.03, -1.47, -2.01, -3.77, -1.82],
        "Dividend paid (Rs Cr, cash basis)":         [42.66, 208.88, 375.57, 324.22, 198.58, 444.21],
        # Profit for the year is hardcoded directly (includes tiny discontinued-ops effect FY21-24)
        "Profit for the year (PAT)":                 [296.86, 624.80, 889.95, 1125.53, 1172.08, 915.10],
        "Standalone Total revenue from operations":  [1250.47, 2237.67, 2984.08, 4246.65, 5172.48, 5054.07],
        "Standalone PAT":                            [290.40, 614.87, 881.74, 1133.07, 1215.95, 1022.71],
    }
    for name, vals in hist.items():
        rr = PL[name]
        for c, v in zip(HIST_COLS, vals):
            ws[f"{c}{rr}"] = v
        fmt_row(ws, rr, cols=HIST_COLS, fmt=NUM2)

    # Fees and commission income + Total revenue: link to Revenue Model for ALL columns
    for c in COLS:
        ws[f"{c}{PL['Fees and commission income']}"] = f"=+'Revenue Model'!{c}{REV['Fees and commission income (= B above)']}"
        ws[f"{c}{PL['Interest income']}"] = f"=+'Revenue Model'!{c}{REV['Interest income (= D above)']}"
        ws[f"{c}{PL['Net gain on fair value changes']}"] = f"=+'Revenue Model'!{c}{REV['Net gain on fair value changes (= C above)']}"
        ws[f"{c}{PL['Total revenue from operations']}"] = (
            f"=+{c}{PL['Interest income']}+{c}{PL['Fees and commission income']}+{c}{PL['Net gain on fair value changes']}")
        ws[f"{c}{PL['Total income']}"] = f"=+{c}{PL['Total revenue from operations']}+{c}{PL['Other income']}"
        ws[f"{c}{PL['Total expenses']}"] = (
            f"=+{c}{PL['Finance costs']}+{c}{PL['Fees and commission expense']}+{c}{PL['Impairment on financial instruments']}"
            f"+{c}{PL['Employee benefits expenses']}+{c}{PL['Depreciation, amortisation & impairment']}+{c}{PL['Other expenses']}")
        ws[f"{c}{PL['EBITDA (memo)']}"] = (
            f"=+{c}{PL['Total income']}-({c}{PL['Total expenses']}-{c}{PL['Finance costs']}-{c}{PL['Depreciation, amortisation & impairment']})")
        ws[f"{c}{PL['EBITDA margin %']}"] = f"=+{c}{PL['EBITDA (memo)']}/{c}{PL['Total income']}"
        ws[f"{c}{PL['EBIT (memo)']}"] = f"=+{c}{PL['EBITDA (memo)']}-{c}{PL['Depreciation, amortisation & impairment']}"
        ws[f"{c}{PL['Profit before share of associate & tax']}"] = f"=+{c}{PL['Total income']}-{c}{PL['Total expenses']}"
        ws[f"{c}{PL['Profit before tax']}"] = f"=+{c}{PL['Profit before share of associate & tax']}+{c}{PL['Share of profit/(loss) of associate']}"
        ws[f"{c}{PL['Total income tax expense']}"] = f"=+{c}{PL['Current tax']}+{c}{PL['Deferred tax']}+{c}{PL['Tax for earlier years']}"
        ws[f"{c}{PL['Effective tax rate %']}"] = f"=+{c}{PL['Total income tax expense']}/{c}{PL['Profit before tax']}"
        ws[f"{c}{PL['PAT margin %']}"] = f"=+{c}{PL['Profit for the year (PAT)']}/{c}{PL['Total income']}"
        ws[f"{c}{PL['Total comprehensive income']}"] = f"=+{c}{PL['Profit for the year (PAT)']}+{c}{PL['Other comprehensive income (net of tax)']}"
        ws[f"{c}{PL['Net Total Income (Revenue - F&C expense - Finance costs)']}"] = (
            f"=+{c}{PL['Total revenue from operations']}-{c}{PL['Fees and commission expense']}-{c}{PL['Finance costs']}")
        ws[f"{c}{PL['EBDAT (Net Total Income - Employee cost - Other expenses)']}"] = (
            f"=+{c}{PL['Net Total Income (Revenue - F&C expense - Finance costs)']}-{c}{PL['Employee benefits expenses']}-{c}{PL['Other expenses']}")
        ws[f"{c}{PL['EBDAT margin %']}"] = (
            f"=+{c}{PL['EBDAT (Net Total Income - Employee cost - Other expenses)']}/{c}{PL['Net Total Income (Revenue - F&C expense - Finance costs)']}")
        ws[f"{c}{PL['Equity share capital (Rs Cr, link: Balance Sheet)']}"] = f"=+'Balance Sheet'!{c}{BS['Equity share capital']}"
        ws[f"{c}{PL['Shares outstanding (Cr, Re1 face-value-equivalent)']}"] = f"=+'Balance Sheet'!{c}{BS['Number of shares (Cr, Re1 face-value-equivalent)']}"
        ws[f"{c}{PL['Face value (Rs)']}"] = 1
        ws[f"{c}{PL['Basic EPS (Rs)']}"] = f"=+{c}{PL['Profit for the year (PAT)']}/{c}{PL['Shares outstanding (Cr, Re1 face-value-equivalent)']}"
        ws[f"{c}{PL['Dividend payout ratio %']}"] = f"=+{c}{PL['Dividend paid (Rs Cr, cash basis)']}/{c}{PL['Profit for the year (PAT)']}"
        ws[f"{c}{PL['DPS (Rs)']}"] = f"=+{c}{PL['Dividend paid (Rs Cr, cash basis)']}/{c}{PL['Shares outstanding (Cr, Re1 face-value-equivalent)']}"
        ws[f"{c}{PL['Net worth (Rs Cr, link: Balance Sheet)']}"] = f"=+'Balance Sheet'!{c}{BS['Net worth (Equity share capital + Other equity)']}"
        ws[f"{c}{PL['Book value per share (Rs, link: Balance Sheet)']}"] = f"=+'Balance Sheet'!{c}{BS['Book value per share (Rs)']}"
        ws[f"{c}{PL['CMP (Rs, link: Assumptions)']}"] = f"=+{A}!{c}{ar('Current Market Price - CMP (Rs)')}"
        ws[f"{c}{PL['Consolidated PAT as % of Standalone PAT']}"] = f"=+{c}{PL['Profit for the year (PAT)']}/{c}{PL['Standalone PAT']}"
        pc = prevcol(c)
        if pc:
            for numname, pctname in [
                ("Total revenue from operations", "Total revenue YoY growth %"),
                ("Total expenses", "Total expenses YoY growth %"),
                ("Profit for the year (PAT)", "PAT YoY growth %"),
            ]:
                ws[f"{c}{PL[pctname]}"] = f"=+{c}{PL[numname]}/{pc}{PL[numname]}-1"
            ws[f"{c}{PL['Return on Equity % (PAT / avg Net worth)']}"] = (
                f"=+{c}{PL['Profit for the year (PAT)']}/AVERAGE({pc}{PL['Net worth (Rs Cr, link: Balance Sheet)']},{c}{PL['Net worth (Rs Cr, link: Balance Sheet)']})")
            ws[f"{c}{PL['Return on Assets % (PAT / avg Total assets)']}"] = (
                f"=+{c}{PL['Profit for the year (PAT)']}/AVERAGE('Balance Sheet'!{pc}{BS['TOTAL ASSETS']},'Balance Sheet'!{c}{BS['TOTAL ASSETS']})")

    # Standalone EBDAT margin memo: full standalone P&L (F&C expense/finance cost/employee/other cost
    # split) is not built separately -- historical is left blank; forecast shown at management's guided
    # 45-50% band midpoint (see Quarterly tab for the actual quarterly trend, which ranged 24-45% in
    # FY26 depending on seasonality/IPL marketing spend).
    for c in FCST_COLS:
        ws[f"{c}{PL['Standalone EBDAT margin %']}"] = 0.475

    # ---------------- forecast formulas for remaining independent lines ----------------
    fcst_map = {
        "Employee benefits expenses": "Employee benefits expense growth % YoY (Consolidated)",
        "Other expenses": "Other expenses growth % YoY (Consolidated)",
        "Depreciation, amortisation & impairment": "Depreciation & amortisation growth % YoY (Consolidated)",
    }
    for name, aname in fcst_map.items():
        rr = PL[name]
        arow = ar(aname)
        for c in FCST_COLS:
            pc = prevcol(c)
            ws[f"{c}{rr}"] = f"=+{pc}{rr}*(1+{A}!{c}{arow})"

    # Finance costs: opening (prior-year closing) borrowings x rate
    rr = PL["Finance costs"]
    arow = ar("Finance costs (% of opening borrowings, Consolidated)")
    for c in FCST_COLS:
        pc = prevcol(c)
        ws[f"{c}{rr}"] = (
            f"=+('Balance Sheet'!{pc}{BS['Debt securities']}+'Balance Sheet'!{pc}{BS['Borrowings (other than debt securities)']})"
            f"*{A}!{c}{arow}")

    # Fees and commission expense: % of F&C income, same year
    rr = PL["Fees and commission expense"]
    arow = ar("Fees and commission expense (% of Fees & commission income, Consolidated)")
    for c in FCST_COLS:
        ws[f"{c}{rr}"] = f"=+{c}{PL['Fees and commission income']}*{A}!{c}{arow}"

    # Impairment: bps of average Loans book
    rr = PL["Impairment on financial instruments"]
    arow = ar("Impairment on fin. instruments (bps of average Loans book, Consolidated)")
    for c in FCST_COLS:
        pc = prevcol(c)
        ws[f"{c}{rr}"] = (
            f"=+AVERAGE('Balance Sheet'!{pc}{BS['Loans (Client Funding / MTF book)']},"
            f"'Balance Sheet'!{c}{BS['Loans (Client Funding / MTF book)']})*{A}!{c}{arow}")

    # Other income: hold flat at last actual
    rr = PL["Other income"]
    for c in FCST_COLS:
        pc = prevcol(c)
        ws[f"{c}{rr}"] = f"=+{pc}{rr}"

    # Share of profit/(loss) of associate: hold flat at last actual (small)
    rr = PL["Share of profit/(loss) of associate"]
    for c in FCST_COLS:
        pc = prevcol(c)
        ws[f"{c}{rr}"] = f"=+{pc}{rr}"

    # Tax: current + deferred computed via effective tax rate on PBT; tax for earlier years = 0
    for c in FCST_COLS:
        arow = ar("Effective tax rate %")
        ws[f"{c}{PL['Current tax']}"] = f"=+{c}{PL['Profit before tax']}*{A}!{c}{arow}"
        ws[f"{c}{PL['Deferred tax']}"] = 0
        ws[f"{c}{PL['Tax for earlier years']}"] = 0

    # PAT (forecast) = PBT - total tax
    rr = PL["Profit for the year (PAT)"]
    for c in FCST_COLS:
        ws[f"{c}{rr}"] = f"=+{c}{PL['Profit before tax']}-{c}{PL['Total income tax expense']}"

    # OCI: hold flat at last actual (small)
    rr = PL["Other comprehensive income (net of tax)"]
    for c in FCST_COLS:
        pc = prevcol(c)
        ws[f"{c}{rr}"] = f"=+{pc}{rr}"

    # Dividend paid: payout ratio x PAT
    rr = PL["Dividend paid (Rs Cr, cash basis)"]
    arow = ar("Dividend payout ratio (% of Consolidated PAT)")
    for c in FCST_COLS:
        ws[f"{c}{rr}"] = f"=+{c}{PL['Profit for the year (PAT)']}*{A}!{c}{arow}"

    # Standalone memo forecast: grow with the same growth used for consol lines (proxy, since we don't
    # build a full separate standalone P&L for the forecast years)
    for name in ["Standalone Total revenue from operations", "Standalone PAT"]:
        rr = PL[name]
        driver = "Total revenue from operations" if "revenue" in name.lower() else "Profit for the year (PAT)"
        for c in FCST_COLS:
            pc = prevcol(c)
            ws[f"{c}{rr}"] = f"=+{pc}{rr}*({c}{PL[driver]}/{pc}{PL[driver]})"

    # ---------------- number formats ----------------
    money_rows = ["Interest income","Fees and commission income","Net gain on fair value changes",
        "Total revenue from operations","Other income","Total income","Finance costs",
        "Fees and commission expense","Impairment on financial instruments","Employee benefits expenses",
        "Depreciation, amortisation & impairment","Other expenses","Total expenses","EBITDA (memo)",
        "EBIT (memo)","Profit before share of associate & tax","Share of profit/(loss) of associate",
        "Profit before tax","Current tax","Deferred tax","Tax for earlier years","Total income tax expense",
        "Profit for the year (PAT)","Other comprehensive income (net of tax)","Total comprehensive income",
        "Net Total Income (Revenue - F&C expense - Finance costs)","EBDAT (Net Total Income - Employee cost - Other expenses)",
        "Equity share capital (Rs Cr, link: Balance Sheet)","Dividend paid (Rs Cr, cash basis)",
        "Net worth (Rs Cr, link: Balance Sheet)","Market Cap (Rs Cr)",
        "Standalone Total revenue from operations","Standalone PAT"]
    for name in money_rows:
        fmt_row(ws, PL[name], fmt=NUM2)
    pct_rows = ["Total revenue YoY growth %","Total expenses YoY growth %","EBITDA margin %",
        "Effective tax rate %","PAT margin %","PAT YoY growth %","EBDAT margin %",
        "Dividend payout ratio %","Return on Equity % (PAT / avg Net worth)",
        "Return on Assets % (PAT / avg Total assets)","Standalone EBDAT margin %",
        "Consolidated PAT as % of Standalone PAT"]
    for name in pct_rows:
        fmt_row(ws, PL[name], fmt=PCT1)
    rs_rows = ["Basic EPS (Rs)","DPS (Rs)","Book value per share (Rs, link: Balance Sheet)",
        "CMP (Rs, link: Assumptions)","Face value (Rs)"]
    for name in rs_rows:
        fmt_row(ws, PL[name], fmt=RS2)
    fmt_row(ws, PL["Shares outstanding (Cr, Re1 face-value-equivalent)"], fmt=NUM2)
    fmt_row(ws, PL["P/E (x)"], fmt=X2)
    fmt_row(ws, PL["P/BV (x)"], fmt=X2)

    for bold_row in ["Total revenue from operations","Total income","Total expenses","Profit before tax",
                     "Profit for the year (PAT)","EBDAT (Net Total Income - Employee cost - Other expenses)"]:
        ws[f"A{PL[bold_row]}"].font = BOLD

build_pl()
print("P&L sheet built")

# ======================================================================
# CASH FLOW (CONSOLIDATED)
# ======================================================================
CF = {}
def build_cf():
    ws = ws_cf
    year_header(ws, title="Angel One Ltd - Consolidated Cash Flow Statement (Rs Crore)")
    colwidths(ws)

    r = 6
    def rowdef(name, r_):
        CF[name] = r_
        label(ws, r_, name)

    section(ws, r, "CASH FLOW FROM OPERATING ACTIVITIES"); r += 1
    rowdef("Profit before tax", r); r += 1
    rowdef("Add: Depreciation, amortisation & impairment", r); r += 1
    rowdef("Add: Finance costs", r); r += 1
    rowdef("Add: Impairment on financial instruments", r); r += 1
    rowdef("Add: ESOP non-cash expense", r); r += 1
    rowdef("Less: Net gain on fair value changes", r); r += 1
    rowdef("Operating profit before working capital changes", r); r += 1
    r += 1
    section(ws, r, "CHANGES IN WORKING CAPITAL"); r += 1
    rowdef("(Increase)/Decrease in Loans (Client Funding book)", r); r += 1
    rowdef("(Increase)/Decrease in Trade receivables", r); r += 1
    rowdef("(Increase)/Decrease in Other financial assets", r); r += 1
    rowdef("(Increase)/Decrease in Other non-financial assets", r); r += 1
    rowdef("Increase/(Decrease) in Trade payables", r); r += 1
    rowdef("Increase/(Decrease) in Provisions", r); r += 1
    rowdef("Increase/(Decrease) in Other financial liabilities", r); r += 1
    rowdef("Increase/(Decrease) in Other non-financial liabilities", r); r += 1
    rowdef("Total change in working capital", r); r += 1
    rowdef("Less: Taxes paid", r); r += 1
    rowdef("Other operating adjustments (bal. fig., historical only -- see Notes)", r); r += 1
    rowdef("Net cash from/(used in) operating activities (CFO)", r); r += 1
    r += 1
    section(ws, r, "CASH FLOW FROM INVESTING ACTIVITIES"); r += 1
    rowdef("Purchase of PPE / ROU / Intangibles (net capex)", r); r += 1
    rowdef("(Purchase)/Sale of investments", r); r += 1
    rowdef("Net (investment in)/redemption of bank deposits", r); r += 1
    rowdef("Change in investment property", r); r += 1
    rowdef("Other investing adjustments (bal. fig., historical only -- see Notes)", r); r += 1
    rowdef("Net cash from/(used in) investing activities (CFI)", r); r += 1
    r += 1
    section(ws, r, "CASH FLOW FROM FINANCING ACTIVITIES"); r += 1
    rowdef("Proceeds from issue of equity shares", r); r += 1
    rowdef("Proceeds/(repayment) of debt securities (net)", r); r += 1
    rowdef("Proceeds/(repayment) of borrowings (net)", r); r += 1
    rowdef("Payment of lease liabilities (net)", r); r += 1
    rowdef("Interest paid", r); r += 1
    rowdef("Dividend paid", r); r += 1
    rowdef("Other financing adjustments (bal. fig., historical only -- see Notes)", r); r += 1
    rowdef("Net cash from/(used in) financing activities (CFF)", r); r += 1
    r += 1
    rowdef("Net increase/(decrease) in cash", r); r += 1
    rowdef("Cash and cash equivalents at start of year", r); r += 1
    rowdef("Cash and cash equivalents at end of year", r); r += 1
    rowdef("Check vs Balance Sheet cash line", r); r += 1

    # ---------------- historical actual summary (Section 6, consolidated) ----------------
    hist_cfo = [-1198.67, 557.55, 804.20, -329.90, -1859.84, -4141.74]
    hist_cfi = [24.80, -52.35, -185.11, -91.05, -340.82, -110.93]
    hist_cff = [894.12, -165.13, -908.13, 1330.88, 1916.90, 3655.82]
    hist_open_cash = [361.80, 82.04, 422.11, 133.06, 1042.98, 759.22]
    for name, vals in [
        ("Net cash from/(used in) operating activities (CFO)", hist_cfo),
        ("Net cash from/(used in) investing activities (CFI)", hist_cfi),
        ("Net cash from/(used in) financing activities (CFF)", hist_cff),
    ]:
        rr = CF[name]
        for c, v in zip(HIST_COLS, vals):
            ws[f"{c}{rr}"] = v
        fmt_row(ws, rr, cols=HIST_COLS, fmt=NUM2)
        ws[f"A{rr}"].font = BOLD

    rr_open = CF["Cash and cash equivalents at start of year"]
    ws[f"B{rr_open}"] = hist_open_cash[0]
    ws[f"B{rr_open}"].number_format = NUM2

    # ---------------- uniform formulas across ALL columns ----------------
    for c in COLS:
        pc = prevcol(c)
        ws[f"{c}{CF['Net increase/(decrease) in cash']}"] = (
            f"=+{c}{CF['Net cash from/(used in) operating activities (CFO)']}"
            f"+{c}{CF['Net cash from/(used in) investing activities (CFI)']}"
            f"+{c}{CF['Net cash from/(used in) financing activities (CFF)']}")
        if pc:
            ws[f"{c}{rr_open}"] = f"=+{pc}{CF['Cash and cash equivalents at end of year']}"
        ws[f"{c}{CF['Cash and cash equivalents at end of year']}"] = (
            f"=+{c}{CF['Net increase/(decrease) in cash']}+{c}{rr_open}")
        ws[f"{c}{CF['Check vs Balance Sheet cash line']}"] = (
            f"=+{c}{CF['Cash and cash equivalents at end of year']}-'Balance Sheet'!{c}{BS['Cash and cash equivalents']}")

    for name in ["Net increase/(decrease) in cash", "Cash and cash equivalents at start of year",
                 "Cash and cash equivalents at end of year", "Check vs Balance Sheet cash line"]:
        fmt_row(ws, CF[name])

    # ---------------- forecast-only detailed indirect-method build (H, I, J) ----------------
    for c in FCST_COLS:
        pc = prevcol(c)
        ws[f"{c}{CF['Profit before tax']}"] = f"=+'P&L'!{c}{PL['Profit before tax']}"
        ws[f"{c}{CF['Add: Depreciation, amortisation & impairment']}"] = f"=+'P&L'!{c}{PL['Depreciation, amortisation & impairment']}"
        ws[f"{c}{CF['Add: Finance costs']}"] = f"=+'P&L'!{c}{PL['Finance costs']}"
        ws[f"{c}{CF['Add: Impairment on financial instruments']}"] = f"=+'P&L'!{c}{PL['Impairment on financial instruments']}"
        ws[f"{c}{CF['Add: ESOP non-cash expense']}"] = (
            f"=+'P&L'!{c}{PL['Employee benefits expenses']}*{A}!{c}{ar('ESOP expense as % of Employee benefits expense (Consolidated, memo)')}")
        ws[f"{c}{CF['Less: Net gain on fair value changes']}"] = f"=-'P&L'!{c}{PL['Net gain on fair value changes']}"
        ws[f"{c}{CF['Operating profit before working capital changes']}"] = (
            f"=+{c}{CF['Profit before tax']}+{c}{CF['Add: Depreciation, amortisation & impairment']}"
            f"+{c}{CF['Add: Finance costs']}+{c}{CF['Add: Impairment on financial instruments']}"
            f"+{c}{CF['Add: ESOP non-cash expense']}+{c}{CF['Less: Net gain on fair value changes']}")

        ws[f"{c}{CF['(Increase)/Decrease in Loans (Client Funding book)']}"] = (
            f"=-('Balance Sheet'!{c}{BS['Loans (Client Funding / MTF book)']}-'Balance Sheet'!{pc}{BS['Loans (Client Funding / MTF book)']})")
        ws[f"{c}{CF['(Increase)/Decrease in Trade receivables']}"] = (
            f"=-('Balance Sheet'!{c}{BS['Trade receivables']}-'Balance Sheet'!{pc}{BS['Trade receivables']})")
        ws[f"{c}{CF['(Increase)/Decrease in Other financial assets']}"] = (
            f"=-('Balance Sheet'!{c}{BS['Other financial assets']}-'Balance Sheet'!{pc}{BS['Other financial assets']})")
        ws[f"{c}{CF['(Increase)/Decrease in Other non-financial assets']}"] = (
            f"=-('Balance Sheet'!{c}{BS['Other non-financial assets']}-'Balance Sheet'!{pc}{BS['Other non-financial assets']})")
        ws[f"{c}{CF['Increase/(Decrease) in Trade payables']}"] = (
            f"=+('Balance Sheet'!{c}{BS['Trade payables']}-'Balance Sheet'!{pc}{BS['Trade payables']})")
        ws[f"{c}{CF['Increase/(Decrease) in Provisions']}"] = (
            f"=+('Balance Sheet'!{c}{BS['Provisions']}-'Balance Sheet'!{pc}{BS['Provisions']})")
        ws[f"{c}{CF['Increase/(Decrease) in Other financial liabilities']}"] = (
            f"=+('Balance Sheet'!{c}{BS['Other financial liabilities']}-'Balance Sheet'!{pc}{BS['Other financial liabilities']})")
        ws[f"{c}{CF['Increase/(Decrease) in Other non-financial liabilities']}"] = (
            f"=+('Balance Sheet'!{c}{BS['Other non-financial liabilities']}-'Balance Sheet'!{pc}{BS['Other non-financial liabilities']})")
        ws[f"{c}{CF['Total change in working capital']}"] = (
            f"=+{c}{CF['(Increase)/Decrease in Loans (Client Funding book)']}"
            f"+{c}{CF['(Increase)/Decrease in Trade receivables']}"
            f"+{c}{CF['(Increase)/Decrease in Other financial assets']}"
            f"+{c}{CF['(Increase)/Decrease in Other non-financial assets']}"
            f"+{c}{CF['Increase/(Decrease) in Trade payables']}"
            f"+{c}{CF['Increase/(Decrease) in Provisions']}"
            f"+{c}{CF['Increase/(Decrease) in Other financial liabilities']}"
            f"+{c}{CF['Increase/(Decrease) in Other non-financial liabilities']}")
        ws[f"{c}{CF['Less: Taxes paid']}"] = f"=-'P&L'!{c}{PL['Total income tax expense']}"
        ws[f"{c}{CF['Other operating adjustments (bal. fig., historical only -- see Notes)']}"] = 0
        ws[f"{c}{CF['Net cash from/(used in) operating activities (CFO)']}"] = (
            f"=+{c}{CF['Operating profit before working capital changes']}+{c}{CF['Total change in working capital']}"
            f"+{c}{CF['Less: Taxes paid']}+{c}{CF['Other operating adjustments (bal. fig., historical only -- see Notes)']}")

        ws[f"{c}{CF['Purchase of PPE / ROU / Intangibles (net capex)']}"] = (
            f"=-(('Balance Sheet'!{c}{BS['Property, plant & equipment']}-'Balance Sheet'!{pc}{BS['Property, plant & equipment']})"
            f"+('Balance Sheet'!{c}{BS['Right-of-use assets']}-'Balance Sheet'!{pc}{BS['Right-of-use assets']})"
            f"+('Balance Sheet'!{c}{BS['Capital work-in-progress']}-'Balance Sheet'!{pc}{BS['Capital work-in-progress']})"
            f"+('Balance Sheet'!{c}{BS['Intangible assets under development']}-'Balance Sheet'!{pc}{BS['Intangible assets under development']})"
            f"+('Balance Sheet'!{c}{BS['Intangible assets']}-'Balance Sheet'!{pc}{BS['Intangible assets']}))")
        ws[f"{c}{CF['(Purchase)/Sale of investments']}"] = (
            f"=-('Balance Sheet'!{c}{BS['Investments']}-'Balance Sheet'!{pc}{BS['Investments']})")
        ws[f"{c}{CF['Net (investment in)/redemption of bank deposits']}"] = (
            f"=-('Balance Sheet'!{c}{BS['Bank balance other than cash']}-'Balance Sheet'!{pc}{BS['Bank balance other than cash']})")
        ws[f"{c}{CF['Change in investment property']}"] = (
            f"=-('Balance Sheet'!{c}{BS['Investment property']}-'Balance Sheet'!{pc}{BS['Investment property']})")
        ws[f"{c}{CF['Other investing adjustments (bal. fig., historical only -- see Notes)']}"] = 0
        # NOTE: "Net (investment)/redemption of bank deposits" is DELIBERATELY excluded from
        # the CFI subtotal below. Bank balance other than cash is the Balance Sheet's plug
        # (= Total Liab&Equity - all other assets incl. Cash), and Cash itself is driven by
        # this Cash Flow statement -- including the bank-deposit line in CFI would make
        # Cash depend on Bank depend on Cash: a circular reference. The line is kept as a
        # memo/disclosure item only (it still correctly shows BS!bank(t)-BS!bank(t-1)).
        ws[f"{c}{CF['Net cash from/(used in) investing activities (CFI)']}"] = (
            f"=+{c}{CF['Purchase of PPE / ROU / Intangibles (net capex)']}+{c}{CF['(Purchase)/Sale of investments']}"
            f"+{c}{CF['Change in investment property']}+{c}{CF['Other investing adjustments (bal. fig., historical only -- see Notes)']}")

        ws[f"{c}{CF['Proceeds from issue of equity shares']}"] = (
            f"=+('Balance Sheet'!{c}{BS['Equity share capital']}-'Balance Sheet'!{pc}{BS['Equity share capital']})")
        ws[f"{c}{CF['Proceeds/(repayment) of debt securities (net)']}"] = (
            f"=+('Balance Sheet'!{c}{BS['Debt securities']}-'Balance Sheet'!{pc}{BS['Debt securities']})")
        ws[f"{c}{CF['Proceeds/(repayment) of borrowings (net)']}"] = (
            f"=+('Balance Sheet'!{c}{BS['Borrowings (other than debt securities)']}-'Balance Sheet'!{pc}{BS['Borrowings (other than debt securities)']})")
        ws[f"{c}{CF['Payment of lease liabilities (net)']}"] = (
            f"=+('Balance Sheet'!{c}{BS['Lease liabilities']}-'Balance Sheet'!{pc}{BS['Lease liabilities']})")
        ws[f"{c}{CF['Interest paid']}"] = f"=-'P&L'!{c}{PL['Finance costs']}"
        ws[f"{c}{CF['Dividend paid']}"] = f"=-'P&L'!{c}{PL['Dividend paid (Rs Cr, cash basis)']}"
        ws[f"{c}{CF['Other financing adjustments (bal. fig., historical only -- see Notes)']}"] = 0
        ws[f"{c}{CF['Net cash from/(used in) financing activities (CFF)']}"] = (
            f"=+{c}{CF['Proceeds from issue of equity shares']}+{c}{CF['Proceeds/(repayment) of debt securities (net)']}"
            f"+{c}{CF['Proceeds/(repayment) of borrowings (net)']}+{c}{CF['Payment of lease liabilities (net)']}"
            f"+{c}{CF['Interest paid']}+{c}{CF['Dividend paid']}+{c}{CF['Other financing adjustments (bal. fig., historical only -- see Notes)']}")

        for rname in ["Profit before tax","Add: Depreciation, amortisation & impairment","Add: Finance costs",
            "Add: Impairment on financial instruments","Add: ESOP non-cash expense","Less: Net gain on fair value changes",
            "Operating profit before working capital changes","(Increase)/Decrease in Loans (Client Funding book)",
            "(Increase)/Decrease in Trade receivables","(Increase)/Decrease in Other financial assets",
            "(Increase)/Decrease in Other non-financial assets","Increase/(Decrease) in Trade payables",
            "Increase/(Decrease) in Provisions","Increase/(Decrease) in Other financial liabilities",
            "Increase/(Decrease) in Other non-financial liabilities","Total change in working capital",
            "Less: Taxes paid","Other operating adjustments (bal. fig., historical only -- see Notes)",
            "Purchase of PPE / ROU / Intangibles (net capex)","(Purchase)/Sale of investments",
            "Net (investment in)/redemption of bank deposits","Change in investment property",
            "Other investing adjustments (bal. fig., historical only -- see Notes)",
            "Proceeds from issue of equity shares","Proceeds/(repayment) of debt securities (net)",
            "Proceeds/(repayment) of borrowings (net)","Payment of lease liabilities (net)","Interest paid","Dividend paid",
            "Other financing adjustments (bal. fig., historical only -- see Notes)"]:
            ws[f"{c}{CF[rname]}"].number_format = NUM2

build_cf()
print("Cash Flow sheet built")

# ---------------------------------------------------------------------
# COMPLETE THE HISTORICAL (FY21A-FY26A) DETAILED INDIRECT-METHOD BUILD ON
# CASH FLOW, using the same BS-delta / P&L-link formulas as the forecast
# columns, PLUS a reconciling "Other adjustments" plug row per section so
# the historical detail ties EXACTLY to the audited CFO/CFI/CFF totals
# already hardcoded above (same technique used on the CARE Ratings model:
# pin the totals to the exact AR-reported figures, let one plug line per
# section absorb whatever the simplified BS-delta build doesn't capture).
# ---------------------------------------------------------------------
def wire_cf_historical():
    ws = ws_cf
    # Actual standalone ESOP expense (Section 7b) used as the historical non-cash addback proxy
    # (a real disclosed number here, unlike the flat % ratio used only for forecast years).
    esop_hist = {'B': 0.90, 'C': 15.58, 'D': 52.85, 'E': 62.84, 'F': 97.37, 'G': 168.00}

    for c in HIST_COLS:
        pc = prevcol(c)
        ws[f"{c}{CF['Profit before tax']}"] = f"=+'P&L'!{c}{PL['Profit before tax']}"
        ws[f"{c}{CF['Add: Depreciation, amortisation & impairment']}"] = f"=+'P&L'!{c}{PL['Depreciation, amortisation & impairment']}"
        ws[f"{c}{CF['Add: Finance costs']}"] = f"=+'P&L'!{c}{PL['Finance costs']}"
        ws[f"{c}{CF['Add: Impairment on financial instruments']}"] = f"=+'P&L'!{c}{PL['Impairment on financial instruments']}"
        ws[f"{c}{CF['Add: ESOP non-cash expense']}"] = esop_hist[c]
        ws[f"{c}{CF['Less: Net gain on fair value changes']}"] = f"=-'P&L'!{c}{PL['Net gain on fair value changes']}"
        ws[f"{c}{CF['Operating profit before working capital changes']}"] = (
            f"=+{c}{CF['Profit before tax']}+{c}{CF['Add: Depreciation, amortisation & impairment']}"
            f"+{c}{CF['Add: Finance costs']}+{c}{CF['Add: Impairment on financial instruments']}"
            f"+{c}{CF['Add: ESOP non-cash expense']}+{c}{CF['Less: Net gain on fair value changes']}")

        if pc:
            ws[f"{c}{CF['(Increase)/Decrease in Loans (Client Funding book)']}"] = (
                f"=-('Balance Sheet'!{c}{BS['Loans (Client Funding / MTF book)']}-'Balance Sheet'!{pc}{BS['Loans (Client Funding / MTF book)']})")
            ws[f"{c}{CF['(Increase)/Decrease in Trade receivables']}"] = (
                f"=-('Balance Sheet'!{c}{BS['Trade receivables']}-'Balance Sheet'!{pc}{BS['Trade receivables']})")
            ws[f"{c}{CF['(Increase)/Decrease in Other financial assets']}"] = (
                f"=-('Balance Sheet'!{c}{BS['Other financial assets']}-'Balance Sheet'!{pc}{BS['Other financial assets']})")
            ws[f"{c}{CF['(Increase)/Decrease in Other non-financial assets']}"] = (
                f"=-('Balance Sheet'!{c}{BS['Other non-financial assets']}-'Balance Sheet'!{pc}{BS['Other non-financial assets']})")
            ws[f"{c}{CF['Increase/(Decrease) in Trade payables']}"] = (
                f"=+('Balance Sheet'!{c}{BS['Trade payables']}-'Balance Sheet'!{pc}{BS['Trade payables']})")
            ws[f"{c}{CF['Increase/(Decrease) in Provisions']}"] = (
                f"=+('Balance Sheet'!{c}{BS['Provisions']}-'Balance Sheet'!{pc}{BS['Provisions']})")
            ws[f"{c}{CF['Increase/(Decrease) in Other financial liabilities']}"] = (
                f"=+('Balance Sheet'!{c}{BS['Other financial liabilities']}-'Balance Sheet'!{pc}{BS['Other financial liabilities']})")
            ws[f"{c}{CF['Increase/(Decrease) in Other non-financial liabilities']}"] = (
                f"=+('Balance Sheet'!{c}{BS['Other non-financial liabilities']}-'Balance Sheet'!{pc}{BS['Other non-financial liabilities']})")
            ws[f"{c}{CF['Total change in working capital']}"] = (
                f"=+{c}{CF['(Increase)/Decrease in Loans (Client Funding book)']}"
                f"+{c}{CF['(Increase)/Decrease in Trade receivables']}"
                f"+{c}{CF['(Increase)/Decrease in Other financial assets']}"
                f"+{c}{CF['(Increase)/Decrease in Other non-financial assets']}"
                f"+{c}{CF['Increase/(Decrease) in Trade payables']}"
                f"+{c}{CF['Increase/(Decrease) in Provisions']}"
                f"+{c}{CF['Increase/(Decrease) in Other financial liabilities']}"
                f"+{c}{CF['Increase/(Decrease) in Other non-financial liabilities']}")

            ws[f"{c}{CF['Purchase of PPE / ROU / Intangibles (net capex)']}"] = (
                f"=-(('Balance Sheet'!{c}{BS['Property, plant & equipment']}-'Balance Sheet'!{pc}{BS['Property, plant & equipment']})"
                f"+('Balance Sheet'!{c}{BS['Right-of-use assets']}-'Balance Sheet'!{pc}{BS['Right-of-use assets']})"
                f"+('Balance Sheet'!{c}{BS['Capital work-in-progress']}-'Balance Sheet'!{pc}{BS['Capital work-in-progress']})"
                f"+('Balance Sheet'!{c}{BS['Intangible assets under development']}-'Balance Sheet'!{pc}{BS['Intangible assets under development']})"
                f"+('Balance Sheet'!{c}{BS['Intangible assets']}-'Balance Sheet'!{pc}{BS['Intangible assets']}))")
            ws[f"{c}{CF['(Purchase)/Sale of investments']}"] = (
                f"=-('Balance Sheet'!{c}{BS['Investments']}-'Balance Sheet'!{pc}{BS['Investments']})")
            ws[f"{c}{CF['Net (investment in)/redemption of bank deposits']}"] = (
                f"=-('Balance Sheet'!{c}{BS['Bank balance other than cash']}-'Balance Sheet'!{pc}{BS['Bank balance other than cash']})")
            ws[f"{c}{CF['Change in investment property']}"] = (
                f"=-('Balance Sheet'!{c}{BS['Investment property']}-'Balance Sheet'!{pc}{BS['Investment property']})")

            ws[f"{c}{CF['Proceeds from issue of equity shares']}"] = (
                f"=+('Balance Sheet'!{c}{BS['Equity share capital']}-'Balance Sheet'!{pc}{BS['Equity share capital']})")
            ws[f"{c}{CF['Proceeds/(repayment) of debt securities (net)']}"] = (
                f"=+('Balance Sheet'!{c}{BS['Debt securities']}-'Balance Sheet'!{pc}{BS['Debt securities']})")
            ws[f"{c}{CF['Proceeds/(repayment) of borrowings (net)']}"] = (
                f"=+('Balance Sheet'!{c}{BS['Borrowings (other than debt securities)']}-'Balance Sheet'!{pc}{BS['Borrowings (other than debt securities)']})")
            ws[f"{c}{CF['Payment of lease liabilities (net)']}"] = (
                f"=+('Balance Sheet'!{c}{BS['Lease liabilities']}-'Balance Sheet'!{pc}{BS['Lease liabilities']})")

        ws[f"{c}{CF['Less: Taxes paid']}"] = f"=-'P&L'!{c}{PL['Total income tax expense']}"
        ws[f"{c}{CF['Interest paid']}"] = f"=-'P&L'!{c}{PL['Finance costs']}"
        ws[f"{c}{CF['Dividend paid']}"] = f"=-'P&L'!{c}{PL['Dividend paid (Rs Cr, cash basis)']}"

        # Reconciling plugs: audited total (already hardcoded on the CFO/CFI/CFF rows) minus
        # every other component above -- so the full detailed waterfall foots exactly to the
        # audited figure for every historical year, without touching the audited cells themselves.
        cfo_cell = f"{c}{CF['Net cash from/(used in) operating activities (CFO)']}"
        cfi_cell = f"{c}{CF['Net cash from/(used in) investing activities (CFI)']}"
        cff_cell = f"{c}{CF['Net cash from/(used in) financing activities (CFF)']}"
        ws[f"{c}{CF['Other operating adjustments (bal. fig., historical only -- see Notes)']}"] = (
            f"=+{cfo_cell}-{c}{CF['Operating profit before working capital changes']}"
            f"-{c}{CF['Total change in working capital']}-{c}{CF['Less: Taxes paid']}")
        ws[f"{c}{CF['Other investing adjustments (bal. fig., historical only -- see Notes)']}"] = (
            f"=+{cfi_cell}-{c}{CF['Purchase of PPE / ROU / Intangibles (net capex)']}"
            f"-{c}{CF['(Purchase)/Sale of investments']}-{c}{CF['Change in investment property']}")
        ws[f"{c}{CF['Other financing adjustments (bal. fig., historical only -- see Notes)']}"] = (
            f"=+{cff_cell}-{c}{CF['Proceeds from issue of equity shares']}-{c}{CF['Proceeds/(repayment) of debt securities (net)']}"
            f"-{c}{CF['Proceeds/(repayment) of borrowings (net)']}-{c}{CF['Payment of lease liabilities (net)']}"
            f"-{c}{CF['Interest paid']}-{c}{CF['Dividend paid']}")

        for rname in ["Profit before tax","Add: Depreciation, amortisation & impairment","Add: Finance costs",
            "Add: Impairment on financial instruments","Add: ESOP non-cash expense","Less: Net gain on fair value changes",
            "Operating profit before working capital changes","(Increase)/Decrease in Loans (Client Funding book)",
            "(Increase)/Decrease in Trade receivables","(Increase)/Decrease in Other financial assets",
            "(Increase)/Decrease in Other non-financial assets","Increase/(Decrease) in Trade payables",
            "Increase/(Decrease) in Provisions","Increase/(Decrease) in Other financial liabilities",
            "Increase/(Decrease) in Other non-financial liabilities","Total change in working capital",
            "Less: Taxes paid","Other operating adjustments (bal. fig., historical only -- see Notes)",
            "Purchase of PPE / ROU / Intangibles (net capex)","(Purchase)/Sale of investments",
            "Net (investment in)/redemption of bank deposits","Change in investment property",
            "Other investing adjustments (bal. fig., historical only -- see Notes)",
            "Proceeds from issue of equity shares","Proceeds/(repayment) of debt securities (net)",
            "Proceeds/(repayment) of borrowings (net)","Payment of lease liabilities (net)","Interest paid","Dividend paid",
            "Other financing adjustments (bal. fig., historical only -- see Notes)"]:
            ws[f"{c}{CF[rname]}"].number_format = NUM2

wire_cf_historical()
print("Cash Flow historical (FY21A-FY26A) detail wired, reconciling exactly to audited totals")

# ---------------------------------------------------------------------
# COMPLETE THE HISTORICAL (FY21A-FY26A) COLUMNS ON ASSUMPTIONS -- these were
# previously blank; every row now shows the IMPLIED historical actual ratio
# via a formula link back to Revenue Model / Balance Sheet / P&L / Cash Flow,
# matching the house CARE-template convention (edit the SOURCE tab, not this
# one, to correct a historical figure -- this tab just displays the ratio).
# ---------------------------------------------------------------------
def wire_assumptions_historical():
    ws = ws_ass

    # rows with a direct link to an already-computed ratio/growth row elsewhere (no pc needed)
    direct_links = {
        "Brokerage income growth % YoY (Standalone)": lambda c, pc: f"=+'Revenue Model'!{c}{REV['Brokerage YoY growth %']}",
        "Depository (DP) income growth % YoY (Standalone)": lambda c, pc: f"=+'Revenue Model'!{c}{REV['Depository income YoY growth %']}",
        "Distribution income growth % YoY (Standalone)": lambda c, pc: f"=+'Revenue Model'!{c}{REV['Distribution income YoY growth %']}",
        "Other operating income (Rs Cr, Standalone) - held flat": lambda c, pc: f"=+'Revenue Model'!{c}{REV['Other operating income (Standalone)']}",
        "Consol / Standalone Fees & Commission income uplift factor (x)": lambda c, pc: f"=+'Revenue Model'!{c}{REV['Consol / Standalone uplift factor (x)']}",
        "Net gain on fair value changes (Rs Cr, Consolidated)": lambda c, pc: f"=+'Revenue Model'!{c}{REV['Net gain on fair value changes']}",
        "Client Funding Book (Loans) growth % YoY (Consolidated, period-end)": lambda c, pc: f"=+'Balance Sheet'!{c}{BS['Loans YoY growth %']}",
        "Yield on Opening Interest-Earning Assets % (Consolidated)": lambda c, pc: f"=+'Revenue Model'!{c}{REV['Yield on Opening Interest-Earning Assets %']}",
        "Effective tax rate %": lambda c, pc: f"=+'P&L'!{c}{PL['Effective tax rate %']}",
        "Dividend payout ratio (% of Consolidated PAT)": lambda c, pc: f"=+'P&L'!{c}{PL['Dividend payout ratio %']}",
        "ESOP expense as % of Employee benefits expense (Consolidated, memo)": lambda c, pc: (
            f"=+'Cash Flow'!{c}{CF['Add: ESOP non-cash expense']}/'P&L'!{c}{PL['Employee benefits expenses']}"),
        "Fees and commission expense (% of Fees & commission income, Consolidated)": lambda c, pc: (
            f"=+'P&L'!{c}{PL['Fees and commission expense']}/'P&L'!{c}{PL['Fees and commission income']}"),
    }
    # rows needing a same-tab YoY growth % (skip column B, no FY20 to compare)
    pl_growth = {
        "Employee benefits expense growth % YoY (Consolidated)": PL['Employee benefits expenses'],
        "Other expenses growth % YoY (Consolidated)": PL['Other expenses'],
        "Depreciation & amortisation growth % YoY (Consolidated)": PL['Depreciation, amortisation & impairment'],
    }
    bs_growth = {
        "Investments growth % YoY (Consolidated)": BS['Investments'],
        "Trade receivables growth % YoY": BS['Trade receivables'],
        "Other financial assets growth % YoY": BS['Other financial assets'],
        "Property, plant & equipment growth % YoY (capex-driven)": BS['Property, plant & equipment'],
        "Right-of-use assets growth % YoY": BS['Right-of-use assets'],
        "Intangible assets growth % YoY": BS['Intangible assets'],
        "Other non-financial assets growth % YoY": BS['Other non-financial assets'],
        "Investment property growth % YoY": BS['Investment property'],
        "Trade payables growth % YoY (client float, tracks activity)": BS['Trade payables'],
        "Debt securities growth % YoY": BS['Debt securities'],
        "Borrowings (other than debt securities) growth % YoY": BS['Borrowings (other than debt securities)'],
        "Lease liabilities growth % YoY (tracks ROU assets)": BS['Lease liabilities'],
        "Other financial liabilities growth % YoY": BS['Other financial liabilities'],
        "Provisions growth % YoY (tracks employee cost)": BS['Provisions'],
        "Other non-financial liabilities growth % YoY": BS['Other non-financial liabilities'],
        "Equity share capital growth % YoY (ESOP dilution)": BS['Equity share capital'],
        "Non-controlling interest growth % YoY": BS['Non-controlling interest'],
    }

    for name, fn in direct_links.items():
        rr = ar(name)
        for c in HIST_COLS:
            ws[f"{c}{rr}"] = fn(c, prevcol(c))

    for name, bsrow in pl_growth.items():
        rr = ar(name)
        for c in HIST_COLS:
            pc = prevcol(c)
            if pc:
                ws[f"{c}{rr}"] = f'=IFERROR(\'P&L\'!{c}{bsrow}/\'P&L\'!{pc}{bsrow}-1,"n/a")'

    for name, bsrow in bs_growth.items():
        rr = ar(name)
        for c in HIST_COLS:
            pc = prevcol(c)
            if pc:
                ws[f"{c}{rr}"] = f'=IFERROR(\'Balance Sheet\'!{c}{bsrow}/\'Balance Sheet\'!{pc}{bsrow}-1,"n/a")'

    # Finance costs %: needs opening (prior-year closing) borrowings, so skip column B
    rr = ar("Finance costs (% of opening borrowings, Consolidated)")
    for c in HIST_COLS:
        pc = prevcol(c)
        if pc:
            ws[f"{c}{rr}"] = (
                f"=+'P&L'!{c}{PL['Finance costs']}/('Balance Sheet'!{pc}{BS['Debt securities']}+'Balance Sheet'!{pc}{BS['Borrowings (other than debt securities)']})")

    # Impairment bps: needs average Loans book (prior + current), so skip column B
    rr = ar("Impairment on fin. instruments (bps of average Loans book, Consolidated)")
    for c in HIST_COLS:
        pc = prevcol(c)
        if pc:
            ws[f"{c}{rr}"] = (
                f"=+'P&L'!{c}{PL['Impairment on financial instruments']}/AVERAGE('Balance Sheet'!{pc}{BS['Loans (Client Funding / MTF book)']},'Balance Sheet'!{c}{BS['Loans (Client Funding / MTF book)']})")

    # Current Market Price: no meaningful historical actual (this is a forward valuation input only) -- left blank

wire_assumptions_historical()
print("Assumptions historical (FY21A-FY26A) columns wired to Revenue Model / Balance Sheet / P&L / Cash Flow")

# ---------------------------------------------------------------------
# WIRE BACK: Balance Sheet Cash (=CF closing cash) and Bank balance (PLUG),
# and Other equity roll-forward (= prior + PAT - dividend + OCI)
# ---------------------------------------------------------------------
def wire_bs_plug_and_equity():
    ws = ws_bs
    for c in FCST_COLS:
        pc = prevcol(c)
        # Cash and cash equivalents forecast = Cash Flow statement's closing cash
        ws[f"{c}{BS['Cash and cash equivalents']}"] = f"=+'Cash Flow'!{c}{CF['Cash and cash equivalents at end of year']}"
        # Other equity roll-forward
        ws[f"{c}{BS['Other equity']}"] = (
            f"=+{pc}{BS['Other equity']}+'P&L'!{c}{PL['Profit for the year (PAT)']}"
            f"-'P&L'!{c}{PL['Dividend paid (Rs Cr, cash basis)']}+'P&L'!{c}{PL['Other comprehensive income (net of tax)']}")
    fmt_row(ws, BS['Cash and cash equivalents'], cols=FCST_COLS, fmt=NUM2)
    fmt_row(ws, BS['Other equity'], cols=FCST_COLS, fmt=NUM2)

    # Bank balance other than cash = PLUG so Total Assets = Total Liabilities & Equity, forecast years only
    asset_rows_excl_bank = ["Cash and cash equivalents","Trade receivables","Loans (Client Funding / MTF book)",
        "Investments","Other financial assets","Current tax assets (net)","Deferred tax assets (net)",
        "Investment property","Property, plant & equipment","Right-of-use assets","Capital work-in-progress",
        "Intangible assets under development","Intangible assets","Other non-financial assets"]
    liab_rows = ["Trade payables","Debt securities","Borrowings (other than debt securities)",
        "Lease liabilities","Other financial liabilities","Current tax liabilities (net)",
        "Provisions","Deferred tax liabilities (net)","Other non-financial liabilities",
        "Equity share capital","Other equity","Non-controlling interest"]
    for c in FCST_COLS:
        tl_terms = "+".join(f"{c}{BS[n]}" for n in liab_rows)
        other_assets_terms = "+".join(f"{c}{BS[n]}" for n in asset_rows_excl_bank)
        ws[f"{c}{BS['Bank balance other than cash']}"] = f"=+({tl_terms})-({other_assets_terms})"
    fmt_row(ws, BS['Bank balance other than cash'], cols=FCST_COLS, fmt=NUM2)

wire_bs_plug_and_equity()
print("Balance Sheet plug + equity roll-forward wired")

# ======================================================================
# QUARTERLY (Q1FY26 - Q1FY27)
# ======================================================================
QCOLS = ['B','C','D','E','F']
QLABELS = ['Q1FY26','Q2FY26','Q3FY26','Q4FY26','Q1FY27']
QTR = {}
def build_quarterly():
    ws = ws_qtr
    setc(ws, 2, 'A', "Angel One Ltd - Quarterly Trend (Rs Crore)", bold=True)
    ws["A2"].font = TITLE_FONT
    setc(ws, 4, 'A', 'Particulars', bold=True, fill=SECTION_FILL)
    for c, ql in zip(QCOLS, QLABELS):
        setc(ws, 4, c, ql, bold=True, fill=SECTION_FILL)
    ws.column_dimensions['A'].width = 52
    for c in QCOLS:
        ws.column_dimensions[c].width = 12
    ws.freeze_panes = "B5"

    r = 6
    def rowdef(name, r_):
        QTR[name] = r_
        label(ws, r_, name)

    section(ws, r, "STANDALONE QUARTERLY P&L", span_to='F'); r += 1
    rowdef("S: Interest income", r); r += 1
    rowdef("S: Fees and commission income", r); r += 1
    rowdef("S: Net gain on fair value changes", r); r += 1
    rowdef("S: Total revenue from operations", r); r += 1
    rowdef("S: Other income", r); r += 1
    rowdef("S: Total income", r); r += 1
    rowdef("S: Finance costs", r); r += 1
    rowdef("S: Fees and commission expense", r); r += 1
    rowdef("S: Impairment on financial instruments", r); r += 1
    rowdef("S: Employee benefits expenses", r); r += 1
    rowdef("S: Depreciation, amortisation & impairment", r); r += 1
    rowdef("S: Other expenses", r); r += 1
    rowdef("S: Total expenses", r); r += 1
    rowdef("S: Profit before tax", r); r += 1
    rowdef("S: Total tax expense", r); r += 1
    rowdef("S: Profit for the period (PAT)", r); r += 1
    rowdef("S: Other comprehensive income", r); r += 1
    rowdef("S: Total comprehensive income", r); r += 1
    rowdef("S: Basic EPS (Rs, as printed each qtr - see split note)", r); r += 1
    r += 1
    section(ws, r, "CONSOLIDATED QUARTERLY P&L", span_to='F'); r += 1
    rowdef("C: Interest income", r); r += 1
    rowdef("C: Fees and commission income", r); r += 1
    rowdef("C: Net gain on fair value changes", r); r += 1
    rowdef("C: Total revenue from operations", r); r += 1
    rowdef("C: Other income", r); r += 1
    rowdef("C: Total income", r); r += 1
    rowdef("C: Finance costs", r); r += 1
    rowdef("C: Fees and commission expense", r); r += 1
    rowdef("C: Impairment on financial instruments", r); r += 1
    rowdef("C: Employee benefits expenses", r); r += 1
    rowdef("C: Depreciation, amortisation & impairment", r); r += 1
    rowdef("C: Other expenses", r); r += 1
    rowdef("C: Total expenses", r); r += 1
    rowdef("C: Profit before share of associate & tax", r); r += 1
    rowdef("C: Share of profit/(loss) of associate", r); r += 1
    rowdef("C: Profit before tax", r); r += 1
    rowdef("C: Total tax expense", r); r += 1
    rowdef("C: Profit for the period (PAT)", r); r += 1
    rowdef("C: Other comprehensive income", r); r += 1
    rowdef("C: Total comprehensive income", r); r += 1
    rowdef("C: Basic EPS (Rs, as printed each qtr - see split note)", r); r += 1
    r += 1
    section(ws, r, "OPERATING KPI TREND", span_to='F'); r += 1
    rowdef("Total registered clients (Mn)", r); r += 1
    rowdef("Gross client additions in qtr (Mn)", r); r += 1
    rowdef("Demat A/c market share %", r); r += 1
    rowdef("Overall retail equity turnover market share %", r); r += 1
    rowdef("F&O turnover market share %", r); r += 1
    rowdef("Cash turnover market share %", r); r += 1
    rowdef("Commodity turnover market share %", r); r += 1
    rowdef("Average client funding book (Rs Cr)", r); r += 1
    rowdef("Period-end client funding book (Rs Cr)", r); r += 1
    rowdef("Wealth Mgmt (Ionic) AUM (Rs Cr)", r); r += 1
    rowdef("AMC AUM (Rs Cr)", r); r += 1
    rowdef("MF Distribution AUM (Rs Cr)", r); r += 1
    rowdef("Credit distribution disbursed in qtr (Rs Cr)", r); r += 1
    rowdef("Reported EBDAT margin - Consolidated %", r); r += 1
    rowdef("Reported EBDAT margin - Standalone (Broking & Distribution) %", r); r += 1
    r += 1
    section(ws, r, "CONSOLIDATED BALANCE SHEET SNAPSHOT (Rs Crore, period-end)", span_to='F'); r += 1
    rowdef("Cash, cash equiv. & bank balance", r); r += 1
    rowdef("Client Funding Book", r); r += 1
    rowdef("Total Assets", r); r += 1
    rowdef("Trade Payables", r); r += 1
    rowdef("Borrowings", r); r += 1
    rowdef("Net worth", r); r += 1

    data = {
        "S: Interest income":                            [353.28, 376.14, 437.16, 452.69, 464.32],
        "S: Fees and commission income":                 [763.63, 802.42, 876.09, 976.48, 944.75],
        "S: Net gain on fair value changes":             [0.10, 0.71, 0.80, 0.66, 0.68],
        "S: Other income":                               [3.27, 3.08, 3.24, 8.12, 3.70],
        "S: Finance costs":                              [82.85, 93.10, 126.88, 133.42, 128.87],
        "S: Fees and commission expense":                [168.90, 170.02, 182.63, 198.93, 203.18],
        "S: Impairment on financial instruments":        [-0.50, -0.84, 1.67, 2.77, 0.51],
        "S: Employee benefits expenses":                 [244.23, 240.72, 238.82, 211.24, 220.99],
        "S: Depreciation, amortisation & impairment":    [28.40, 29.03, 29.32, 30.51, 32.31],
        "S: Other expenses":                             [413.81, 333.23, 333.69, 405.94, 464.02],
        "S: Total tax expense":                          [48.68, 80.77, 103.24, 117.61, 92.83],
        "S: Profit for the period (PAT)":                [133.91, 236.31, 301.04, 351.45, 270.74],
        "S: Other comprehensive income":                 [-0.74, -0.27, -0.97, 0.27, -4.08],
        "S: Basic EPS (Rs, as printed each qtr - see split note)": [14.81, 26.08, 33.16, 3.87, 2.97],

        "C: Interest income":                            [356.40, 379.43, 440.86, 455.01, 466.87],
        "C: Fees and commission income":                 [777.95, 816.67, 889.58, 999.96, 957.52],
        "C: Net gain on fair value changes":             [6.18, 5.66, 4.45, 4.46, 5.30],
        "C: Other income":                               [2.56, 2.44, 2.80, 7.82, 4.03],
        "C: Finance costs":                              [82.88, 93.20, 127.10, 133.58, 129.18],
        "C: Fees and commission expense":                [168.92, 170.02, 182.46, 198.84, 203.06],
        "C: Impairment on financial instruments":        [-0.50, -0.81, 1.71, 2.71, 0.55],
        "C: Employee benefits expenses":                 [273.92, 274.47, 274.32, 244.34, 268.62],
        "C: Depreciation, amortisation & impairment":    [29.92, 30.65, 31.50, 32.93, 35.06],
        "C: Other expenses":                             [423.51, 342.68, 347.07, 414.94, 472.57],
        "C: Share of profit/(loss) of associate":        [0.0, 0.0, -0.11, -0.02, 0.0],
        "C: Total tax expense":                          [49.97, 82.27, 104.77, 119.65, 93.27],
        "C: Profit for the period (PAT)":                [114.47, 211.73, 268.66, 320.24, 231.40],
        "C: Other comprehensive income":                 [-0.78, -0.31, -1.01, 0.27, -4.51],
        "C: Basic EPS (Rs, as printed each qtr - see split note)": [12.66, 23.39, 29.59, 3.52, 2.54],

        "Total registered clients (Mn)":                 [32.5, 34.1, 35.7, 37.4, 38.6],
        "Gross client additions in qtr (Mn)":            [1.5, 1.7, 1.7, 1.8, 1.3],
        "Demat A/c market share %":                      [0.163, 0.165, 0.165, 0.167, 0.167],
        "Overall retail equity turnover market share %": [0.197, 0.205, 0.204, 0.204, 0.202],
        "F&O turnover market share %":                   [0.210, 0.217, 0.217, 0.222, 0.222],
        "Cash turnover market share %":                  [0.180, 0.187, 0.183, 0.172, 0.174],
        "Commodity turnover market share %":             [0.570, 0.651, 0.531, 0.541, 0.523],
        "Average client funding book (Rs Cr)":           [4210.0, 5310.0, 5900.0, 5850.0, 6140.0],
        "Period-end client funding book (Rs Cr)":        [4787.6, 5947.4, 5917.3, 5449.4, 7152.5],
        "Wealth Mgmt (Ionic) AUM (Rs Cr)":               [5070.0, 6140.0, 8220.0, 10080.0, 13440.0],
        "AMC AUM (Rs Cr)":                               [340.0, 400.0, 470.0, 360.0, 620.0],
        "MF Distribution AUM (Rs Cr)":                   [13800.0, 15100.0, 17100.0, 16700.0, 20600.0],
        "Credit distribution disbursed in qtr (Rs Cr)":  [230.0, 460.0, 710.0, 610.0, 530.0],
        "Reported EBDAT margin - Consolidated %":        [0.218, 0.345, 0.394, 0.417, 0.327],
        "Reported EBDAT margin - Standalone (Broking & Distribution) %": [0.243, 0.377, 0.430, 0.446, 0.366],

        "Cash, cash equiv. & bank balance":              [12151.0, 10963.4, 13576.4, 16560.5, 14043.0],
        "Client Funding Book":                           [4787.6, 5947.4, 5917.3, 5449.4, 7152.5],
        "Total Assets":                                  [18342.5, 18344.6, 21554.3, 23903.8, 22416.3],
        "Trade Payables":                                [8715.3, 7590.9, 8846.5, 9170.3, 9098.4],
        "Borrowings":                                    [3568.9, 4417.6, 5974.6, 7879.1, 6363.7],
        "Net worth":                                     [5570.9, 5834.1, 6153.7, 6148.9, 6418.6],
    }
    for name, vals in data.items():
        rr = QTR[name]
        for c, v in zip(QCOLS, vals):
            ws[f"{c}{rr}"] = v

    # subtotal formulas (same for standalone 'S:' and consolidated 'C:' blocks)
    for pfx in ["S", "C"]:
        rev = f"{pfx}: Total revenue from operations"
        ti = f"{pfx}: Total income"
        te = f"{pfx}: Total expenses"
        tci = f"{pfx}: Total comprehensive income"
        for c in QCOLS:
            ws[f"{c}{QTR[rev]}"] = f"=+{c}{QTR[pfx+': Interest income']}+{c}{QTR[pfx+': Fees and commission income']}+{c}{QTR[pfx+': Net gain on fair value changes']}"
            ws[f"{c}{QTR[ti]}"] = f"=+{c}{QTR[rev]}+{c}{QTR[pfx+': Other income']}"
            ws[f"{c}{QTR[te]}"] = (
                f"=+{c}{QTR[pfx+': Finance costs']}+{c}{QTR[pfx+': Fees and commission expense']}"
                f"+{c}{QTR[pfx+': Impairment on financial instruments']}+{c}{QTR[pfx+': Employee benefits expenses']}"
                f"+{c}{QTR[pfx+': Depreciation, amortisation & impairment']}+{c}{QTR[pfx+': Other expenses']}")
            if pfx == "S":
                ws[f"{c}{QTR['S: Profit before tax']}"] = f"=+{c}{QTR[ti]}-{c}{QTR[te]}"
                ws[f"{c}{QTR[tci]}"] = f"=+{c}{QTR['S: Profit for the period (PAT)']}+{c}{QTR['S: Other comprehensive income']}"
            else:
                ws[f"{c}{QTR['C: Profit before share of associate & tax']}"] = f"=+{c}{QTR[ti]}-{c}{QTR[te]}"
                ws[f"{c}{QTR['C: Profit before tax']}"] = f"=+{c}{QTR['C: Profit before share of associate & tax']}+{c}{QTR['C: Share of profit/(loss) of associate']}"
                ws[f"{c}{QTR[tci]}"] = f"=+{c}{QTR['C: Profit for the period (PAT)']}+{c}{QTR['C: Other comprehensive income']}"

    money_rows = [k for k in QTR if k.startswith("S:") or k.startswith("C:")]
    for k in money_rows:
        if 'EPS' not in k:
            fmt_row(ws, QTR[k], cols=QCOLS, fmt=NUM2)
        else:
            fmt_row(ws, QTR[k], cols=QCOLS, fmt=RS2)
    for k in ["Demat A/c market share %","Overall retail equity turnover market share %","F&O turnover market share %",
              "Cash turnover market share %","Commodity turnover market share %",
              "Reported EBDAT margin - Consolidated %","Reported EBDAT margin - Standalone (Broking & Distribution) %"]:
        fmt_row(ws, QTR[k], cols=QCOLS, fmt=PCT1)
    for k in ["Total registered clients (Mn)","Gross client additions in qtr (Mn)","Average client funding book (Rs Cr)",
              "Period-end client funding book (Rs Cr)","Wealth Mgmt (Ionic) AUM (Rs Cr)","AMC AUM (Rs Cr)",
              "MF Distribution AUM (Rs Cr)","Credit distribution disbursed in qtr (Rs Cr)",
              "Cash, cash equiv. & bank balance","Client Funding Book","Total Assets","Trade Payables",
              "Borrowings","Net worth"]:
        fmt_row(ws, QTR[k], cols=QCOLS, fmt=NUM2)

    for k in [f"{p}: Total revenue from operations" for p in "SC"] + \
             [f"{p}: Total income" for p in "SC"] + [f"{p}: Total expenses" for p in "SC"] + \
             [f"{p}: Profit for the period (PAT)" for p in "SC"]:
        ws[f"A{QTR[k]}"].font = BOLD

build_quarterly()
print("Quarterly sheet built")

# ======================================================================
# FOOTNOTES
# ======================================================================
def add_footnotes():
    notes_pl = [
        "Notes:",
        "1. CONSOLIDATED financials are the primary statement set (broking + wealth mgmt + AMC + distribution platform); "
        "management also guides on a STANDALONE EBDAT margin (45-50%), shown as a memo below.",
        "2. Per-share metrics (EPS/DPS/BVPS/shares) are presented on a SPLIT-ADJUSTED Re 1 face-value basis for all years "
        "(Angel One did a 1:10 split, Rs10 -> Re1, during FY26). Since Equity Share Capital (Rs Cr) itself is unaffected "
        "by a stock split, Shares (Cr) = Equity Share Capital (Rs Cr) / Re 1 gives a continuous, comparable series "
        "without needing to separately rescale FY21-FY25 EPS.",
        "3. EBDAT = company's own non-GAAP metric = (Total revenue - Fees&Commission expense - Finance costs) - "
        "Employee cost - Other expenses; EBDAT margin = EBDAT / Net Total Income (as defined in investor decks).",
        "4. Standalone Total revenue/PAT for FY27E-FY29E are a simple proxy (scaled using the same YoY growth rate as "
        "the consolidated lines) -- a full separate standalone P&L build was not modelled for forecast years.",
        "5. Segment reporting: Group moved to a single reportable segment from FY24 (previously 3: Broking, Finance & "
        "Investing [Angel Fincap NBFC], Health & allied fitness [discontinued]).",
        "6. CMP in the Valuation block links to Sunidhi!R14 -- enter the live market price there to populate P/E, P/BV "
        "and Market Cap (guarded to show blank rather than #DIV/0! while CMP is 0).",
    ]
    start = max(PL.values()) + 3
    for i, n in enumerate(notes_pl):
        setc(ws_pl, start+i, 'A', n, italic=(i>0))
    ws_pl[f"A{start}"].font = BOLD

    notes_bs = [
        "Notes:",
        "1. 'Bank balance other than cash' is the model's balancing PLUG (= Total Liabilities & Equity - all other "
        "assets, including the Cash Flow-linked Cash line) for forecast years -- this is what keeps Total Assets = "
        "Total Liabilities & Equity by construction. Economically this line is mostly client margin money placed in "
        "fixed deposits with exchanges/clearing corps, so a plug here is a reasonable simplification.",
        "2. 'Loans' = the parent's own margin-trade-financing (client funding/MTF) book. Angel One Ltd itself is NOT "
        "RBI-registered as an NBFC; the group's RBI-registered NBFC is subsidiary Angel Fincap Pvt Ltd (much smaller "
        "book, no CRAR% ever disclosed in the Annual Reports reviewed).",
        "3. Trade payables/Debt securities/Borrowings etc. for FY21-FY22 combine minor presentational regroupings "
        "seen across AR schedules (e.g. Lease liabilities only broken out separately from FY23) -- totals tie exactly "
        "to audited Total Assets = Total Liabilities & Equity every year.",
        "4. Non-controlling interest first appears in FY25 following Angel One Wealth Ltd's issuance of Compulsory "
        "Convertible Debentures (CCDs) to an external investor.",
    ]
    start = max(BS.values()) + 3
    for i, n in enumerate(notes_bs):
        setc(ws_bs, start+i, 'A', n, italic=(i>0))
    ws_bs[f"A{start}"].font = BOLD

    notes_cf = [
        "Notes:",
        "1. Historical (FY21A-FY26A) CFO/CFI/CFF TOTALS are hardcoded audited figures (unchanged). The detailed "
        "indirect-method sub-lines above them are populated for ALL years (historical via Balance Sheet deltas + "
        "P&L links, forecast via the same formulas) via one 'Other adjustments (bal. fig.)' row per section that "
        "reconciles the historical detail EXACTLY to the audited total -- so the full waterfall foots correctly "
        "every year without altering the audited CFO/CFI/CFF cells themselves. That plug is 0 for forecast years "
        "(nothing to reconcile against).",
        "2. FY21A (column B) has no FY20 balance sheet to diff against, so its working-capital/capex/financing "
        "sub-lines are blank and its 'Other adjustments' plug absorbs the full gap versus the audited total for "
        "that one year (Profit before tax/D&A/Finance costs/Impairment/ESOP/Interest paid/Dividend paid are still "
        "shown directly, since those come straight off the P&L and need no prior-year balance).",
        "3. 'Net (investment in)/redemption of bank deposits' is shown for information only and is DELIBERATELY "
        "EXCLUDED from the CFI subtotal used to roll forward cash -- Bank balance is the Balance Sheet's plug, so "
        "including its movement in CFI would create a circular reference (Cash -> CFI -> Bank movement -> Bank plug "
        "-> needs Cash). Cash and cash equivalents is instead driven purely by CFO + CFI(excl. bank) + CFF.",
        "4. ESOP non-cash add-back: historical years use the actual disclosed STANDALONE ESOP expense (Section 7b "
        "of the source extraction) as a proxy for consolidated; forecast years use Employee benefits expense x an "
        "assumed ratio (~15.75%, based on the FY26A actual/consolidated employee cost) -- a separate consolidated "
        "ESOP figure is not disclosed in any year.",
    ]
    start = max(CF.values()) + 3
    for i, n in enumerate(notes_cf):
        setc(ws_cf, start+i, 'A', n, italic=(i>0))
    ws_cf[f"A{start}"].font = BOLD

    notes_rev = [
        "Notes:",
        "1. Section A (Standalone F&C income build) uses the granular Brokerage/Depository/Distribution/Other split "
        "disclosed only at the STANDALONE level in the Annual Reports; Section B grosses this up to consolidated "
        "using an uplift factor (~1.02x, reflecting AMC/Wealth's own small fee income) since the consolidated P&L "
        "does not disclose this split.",
        "2. 'Total Interest-Earning Assets' = Loans (MTF book) + Investments + Bank balance other than cash. Company "
        "discloses 'Interest income' as a single blended P&L line covering MTF interest, FD-under-lien interest, "
        "delayed-payment interest and bank deposit interest -- a clean MTF-only yield cannot be isolated from "
        "disclosed data (flagged explicitly in the source extraction). The yield used here is therefore a BLENDED "
        "proxy computed on an OPENING-BALANCE basis (prior year closing) specifically to avoid a circular reference "
        "with the same-year Balance Sheet.",
        "3. Operating KPIs (client base, market share, ADTO, MTF book, AUM, EBDAT margin) are QUARTERLY data and "
        "live exclusively on the Quarterly tab, not here -- this tab's columns are annual (FY21A-FY29E). Angel "
        "One's investor-deck disclosure format changed twice in the Q1FY26-Q1FY27 window (Q3FY26 and Q1FY27 "
        "redesigns), so some metrics there (e.g. NSE-active client count) are only available for part of that range.",
    ]
    start = max(REV.values()) + 3
    for i, n in enumerate(notes_rev):
        setc(ws_rev, start+i, 'A', n, italic=(i>0))
    ws_rev[f"A{start}"].font = BOLD

    notes_qtr = [
        "Notes:",
        "1. Q4FY26/Q1FY27 EPS figures are on the post-split (Re 1) basis; Q1-Q3FY26 EPS are exactly as printed in "
        "their own contemporaneous filings (pre-split, Rs 10 face value) -- NOT restated here, so do not compare "
        "Q1-Q3FY26 EPS directly against Q4FY26/Q1FY27 EPS without adjusting for the 10:1 split.",
        "2. Period-end Client Funding Book here (from the investor-deck balance sheet summary slide) runs ~5-10% "
        "above the audited standalone/consolidated 'Loans' balance sheet line for the same date (e.g. Rs 5,449 Cr "
        "vs Rs 5,128 Cr at Mar-26) -- likely a scope/definition difference between the deck's own KPI and the "
        "statutory schedule; both figures are shown as sourced rather than force-reconciled.",
        "3. F&O/Cash/Commodity turnover market share use the Q1FY27 deck's own 'Trading Momentum Dashboard' annexure "
        "(most internally consistent single source for the full Q1FY26-Q1FY27 run) in preference to reading the "
        "same series off each quarter's own bar chart, where OCR/label-ordering was less reliable.",
    ]
    start = max(QTR.values()) + 3
    for i, n in enumerate(notes_qtr):
        setc(ws_qtr, start+i, 'A', n, italic=(i>0))
    ws_qtr[f"A{start}"].font = BOLD

    notes_ass = [
        "Notes:",
        "1. All FY27E-FY29E growth-rate and ratio assumptions in this tab are the SINGLE place to adjust the entire "
        "forecast -- every formula in P&L / Balance Sheet / Cash Flow / Revenue Model references this tab, nothing "
        "is hardcoded a second time downstream.",
        "2. Where a historical actual is shown in this tab for context (implied ratio/growth), it is a formula link "
        "back to Revenue Model / Balance Sheet / P&L -- edit the source, not this tab, for historical corrections.",
        "3. Yield/Finance-cost-rate assumptions are calibrated to the OPENING-BALANCE (prior year closing) basis "
        "used throughout the forecast, which avoids circular references but means these %s are not directly "
        "comparable to a same-year-average-based yield calculation some analysts may be used to.",
        "4. Current Market Price is a FORMULA link to Sunidhi!R14 -- that cell is now the single master CMP input "
        "for the whole workbook (type the live price there, not here).",
        "5. FY21A (column B) growth-rate rows are blank -- there is no FY20 balance to compare against. A few "
        "growth rows show 'n/a' in their first non-blank year (Debt securities FY22, Lease liabilities FY23, "
        "Non-controlling interest FY25) because the prior-year base was zero (IFERROR-guarded rather than showing "
        "#DIV/0!).",
    ]
    start = max(ASS_ROWS.values()) + 3
    for i, n in enumerate(notes_ass):
        setc(ws_ass, start+i, 'A', n, italic=(i>0))
    ws_ass[f"A{start}"].font = BOLD

add_footnotes()
print("Footnotes added")

# ======================================================================
# RETROFIT: zero-guard the CMP-dependent valuation formulas on P&L
# (Sunidhi!R14 starts blank -- these would otherwise show #DIV/0!)
# ======================================================================
def guard_pl_valuation():
    ws = ws_pl
    cmp_row = PL['CMP (Rs, link: Assumptions)']
    for c in COLS:
        ws[f"{c}{PL['P/E (x)']}"] = f'=IF({c}{cmp_row}=0,"",{c}{cmp_row}/{c}{PL["Basic EPS (Rs)"]})'
        ws[f"{c}{PL['P/BV (x)']}"] = f'=IF({c}{cmp_row}=0,"",{c}{cmp_row}/{c}{PL["Book value per share (Rs, link: Balance Sheet)"]})'
        ws[f"{c}{PL['Market Cap (Rs Cr)']}"] = f'=IF({c}{cmp_row}=0,"",{c}{cmp_row}*{c}{PL["Shares outstanding (Cr, Re1 face-value-equivalent)"]})'

guard_pl_valuation()
print("P&L valuation formulas zero-guarded")

# ======================================================================
# SUNIDHI TAB (broker one-pager: Valuations Summary / Balance Sheet /
# Financials snapshot / CMP-Target-Upside-Rating box / Income Statement /
# Cash Flow) -- format/layout follows the house "Sunidhi" template used on
# the CARE Ratings model; CONTENT is rebuilt from Angel One's own Division
# III (financial-services) Balance Sheet structure rather than CARE's
# Division II current/non-current schedule, since that split does not
# exist in Angel One's actual disclosed statements.
# ======================================================================
TAN_FILL = PatternFill("solid", fgColor="FFD9D2C9")
SUN_FONT = Font(name="Calibri", size=8)
SUN_FONT_B = Font(name="Calibri", size=8, bold=True)
SUN_FONT_VB = Font(name="Verdana", size=8, bold=True)
NUM_SUN = '#,##0.0_);(#,##0.0)'
NUM_SUN0 = '#,##0_);[Red](#,##0)'
NUM_SUN2 = '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'

# map Sunidhi's local 5-col window (B:F / I:M) -> Angel One's own 9-col scheme
SUN_COLS = ['B','C','D','E','F']
SRC_COLS = ['F','G','H','I','J']            # FY25A, FY26A, FY27E, FY28E, FY29E
SUN_BS_COLS = ['I','J','K','L','M']
SUN_YEARS = ['FY25A','FY26A','FY27E','FY28E','FY29E']

def build_sunidhi():
    ws = sheet("Sunidhi")
    ws.sheet_view.showGridLines = False
    # Zebra striping (tan on even rows) applies ONLY to the Valuation Summary/Income Statement
    # block (cols A:F) and the Balance Sheet/Cash Flow block (cols H:M) -- matching the CARE
    # Ratings Financial Model FY26 Sunidhi tab exactly. The Financials snapshot (cols O:V) and
    # the CMP/Target/Upside/Rating box (cols Q:W) carry NO fill at all in that reference file.
    ZEBRA_COLS = list(range(1, 7)) + list(range(8, 14))   # A:F (1-6) + H:M (8-13)
    for r in range(1, 59):
        for ci in range(1, 24):
            ws.cell(row=r, column=ci).font = SUN_FONT
        if r % 2 == 0:
            for ci in ZEBRA_COLS:
                ws.cell(row=r, column=ci).fill = TAN_FILL

    widths = {'A':16,'B':7,'C':7,'D':7,'E':7,'F':7,'G':2,'H':30,'I':8,'J':8,'K':8,
              'L':8,'M':8,'N':2,'O':7,'P':8,'Q':8,'R':8,'S':7,'T':7,'U':9,'V':7,'W':7}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    def L(cell, text, bold=False, font=None):
        ws[cell] = text
        ws[cell].font = font or (SUN_FONT_B if bold else SUN_FONT)

    def F(cell, formula, fmt=NUM_SUN):
        ws[cell] = formula
        ws[cell].number_format = fmt
        ws[cell].alignment = Alignment(horizontal='right')

    # ---------------- titles & year headers ----------------
    L('A1', 'Valuations Summary', bold=True)
    L('H1', 'Balance Sheet (Rs Cr)', bold=True)
    L('O1', 'Financials', bold=True)
    for cell, txt in zip(['P1','Q1','R1','S1','T1','U1','V1'],
                          ['Revenues','EBITDA','PAT','EPS','P/E','EV/EBITDA','ROE']):
        L(cell, txt, bold=True)
    for cell, txt in zip(['P2','Q2','R2','S2','T2','U2','V2'],
                          ['Rs Cr','Rs Cr','Rs Cr','Rs','x','x','%']):
        L(cell, txt)

    L('A2', 'Year End-March', bold=True); ws['A2'].alignment = Alignment(horizontal='right')
    L('H2', 'Year End-March', bold=True)
    for c, y in zip(SUN_COLS, SUN_YEARS):
        L(f'{c}2', y, bold=True); ws[f'{c}2'].alignment = Alignment(horizontal='right')
    for c, y in zip(SUN_BS_COLS, SUN_YEARS):
        L(f'{c}2', y, bold=True); ws[f'{c}2'].alignment = Alignment(horizontal='right')

    # ---------------- CMP / Target / Upside / Rating box (row 14, cols Q:W) ----------------
    L('Q14', 'CMP', font=Font(name="Calibri", size=8, italic=True))
    F('R14', 0, fmt=NUM_SUN0); ws['R14'].font = SUN_FONT_VB          # <-- MASTER CMP INPUT (fill in live price)
    ws['R14'].fill = PatternFill(patternType='solid', fgColor=Color(indexed=53))  # matches CARE Sunidhi's input-cell highlight
    L('S14', 'Target', font=SUN_FONT_VB)
    ws['V13'] = 22.0; ws['V13'].number_format = '0.0"x"'             # editable target-multiple input
    L('U13', 'Target P/E input ->', font=Font(name="Calibri", size=7, italic=True))
    F('T14', '=V13*F4', fmt=NUM_SUN0); ws['T14'].font = SUN_FONT_VB  # Target = Target P/E x FY29E EPS
    L('U14', 'Upside', font=SUN_FONT_VB)
    F('V14', '=IF(R14=0,"",(T14/R14-1)*100)', fmt=NUM_SUN0); ws['V14'].font = SUN_FONT_VB
    ws['W14'] = '=IF(R14=0,"",IF(V14>15,"Buy",IF(V14<-10,"Sell","Hold")))'
    ws['W14'].font = SUN_FONT_VB
    ws['W14'].alignment = Alignment(horizontal='right')

    # ---------------- A: Valuations Summary (cols A:F) ----------------
    L('A3', 'Per share (Rs)')
    L('A4', 'EPS'); [F(f'{c}4', f"=+'P&L'!{s}{PL['Basic EPS (Rs)']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A5', 'CEPS'); [F(f'{c}5', f"=+('P&L'!{s}{PL['Profit for the year (PAT)']}+'P&L'!{s}{PL['Depreciation, amortisation & impairment']})/'P&L'!{s}{PL['Shares outstanding (Cr, Re1 face-value-equivalent)']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A6', 'BVPS'); [F(f'{c}6', f"=+'P&L'!{s}{PL['Book value per share (Rs, link: Balance Sheet)']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A7', 'DPS'); [F(f'{c}7', f"=+'P&L'!{s}{PL['DPS (Rs)']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A8', 'Payout (%)'); [F(f'{c}8', f"=+'P&L'!{s}{PL['Dividend payout ratio %']}*100") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A9', 'Valuation (x)')
    L('A10', 'P/E'); [F(f'{c}10', f"=IF('P&L'!{s}{PL['P/E (x)']}=\"\",\"\",'P&L'!{s}{PL['P/E (x)']})") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A11', 'P/BV'); [F(f'{c}11', f"=IF('P&L'!{s}{PL['P/BV (x)']}=\"\",\"\",'P&L'!{s}{PL['P/BV (x)']})") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A13', 'Dividend Yield (%)'); [F(f'{c}13', f'=IF($R$14=0,"",{c}7/$R$14*100)') for c in SUN_COLS]
    L('A14', 'Return ratio (%)')
    L('A15', 'EBITDA Margin'); [F(f'{c}15', f"=+'P&L'!{s}{PL['EBITDA margin %']}*100") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A16', 'PAT Margin'); [F(f'{c}16', f"=+'P&L'!{s}{PL['PAT margin %']}*100") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A17', 'ROAE'); [F(f'{c}17', f"=+'P&L'!{s}{PL['Return on Equity % (PAT / avg Net worth)']}*100") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A18', 'ROACE')
    for c, s, ps in zip(SUN_COLS, SRC_COLS, ['E','F','G','H','I']):
        F(f'{c}18', (f"=+'P&L'!{s}{PL['Profit before tax']}/((('Balance Sheet'!{ps}{BS['Net worth (Equity share capital + Other equity)']}"
                      f"+'Balance Sheet'!{ps}{BS['Debt securities']}+'Balance Sheet'!{ps}{BS['Borrowings (other than debt securities)']})"
                      f"+('Balance Sheet'!{s}{BS['Net worth (Equity share capital + Other equity)']}"
                      f"+'Balance Sheet'!{s}{BS['Debt securities']}+'Balance Sheet'!{s}{BS['Borrowings (other than debt securities)']}))/2)*100"))
    L('A19', 'Leverage Ratios (x)')
    L('A20', 'Debt/Equity'); [F(f'{c}20', f"=+('Balance Sheet'!{s}{BS['Debt securities']}+'Balance Sheet'!{s}{BS['Borrowings (other than debt securities)']})/'Balance Sheet'!{s}{BS['Net worth (Equity share capital + Other equity)']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A21', 'Net Debt/Equity'); [F(f'{c}21', f"=+('Balance Sheet'!{s}{BS['Debt securities']}+'Balance Sheet'!{s}{BS['Borrowings (other than debt securities)']}-'Balance Sheet'!{s}{BS['Cash and cash equivalents']}-'Balance Sheet'!{s}{BS['Bank balance other than cash']}-'Balance Sheet'!{s}{BS['Investments']})/'Balance Sheet'!{s}{BS['Net worth (Equity share capital + Other equity)']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A22', 'Interest Coverage'); [F(f'{c}22', f"=IF('P&L'!{s}{PL['Finance costs']}=0,\"NM\",'P&L'!{s}{PL['EBIT (memo)']}/'P&L'!{s}{PL['Finance costs']})") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A23', 'Current ratio (NM - Div III financial-services BS format, no current/non-current split)')
    L('A24', 'Growth Ratios (%)')
    for c, s, ps in zip(SUN_COLS, SRC_COLS, ['E','F','G','H','I']):
        L('A25', 'Income growth'); F(f'{c}25', f"=('P&L'!{s}{PL['Total revenue from operations']}/'P&L'!{ps}{PL['Total revenue from operations']}-1)*100")
        L('A26', 'EBITDA growth'); F(f'{c}26', f"=('P&L'!{s}{PL['EBITDA (memo)']}/'P&L'!{ps}{PL['EBITDA (memo)']}-1)*100")
        L('A27', 'PAT growth'); F(f'{c}27', f"=('P&L'!{s}{PL['Profit for the year (PAT)']}/'P&L'!{ps}{PL['Profit for the year (PAT)']}-1)*100")
    L('A28', 'Turnover Ratios')
    L('A29', 'F.A Turnover x'); [F(f'{c}29', f"=+'P&L'!{s}{PL['Total revenue from operations']}/'Balance Sheet'!{s}{BS['Property, plant & equipment']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A30', 'Inventory Days (NM - broking business carries no inventory)')
    L('A31', 'Debtors Days'); [F(f'{c}31', f"=+'Balance Sheet'!{s}{BS['Trade receivables']}/'P&L'!{s}{PL['Total revenue from operations']}*365") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A32', 'Payable days (Trade payables here = client margin float, not vendor payment terms)'); [F(f'{c}32', f"=+'Balance Sheet'!{s}{BS['Trade payables']}/'P&L'!{s}{PL['Total revenue from operations']}*365") for c, s in zip(SUN_COLS, SRC_COLS)]

    # ---------------- Financials snapshot (cols O:V) ----------------
    for i, (orow, sc) in enumerate(zip(range(3, 8), SUN_COLS)):
        L(f'O{orow}', SUN_YEARS[i])
        F(f'P{orow}', f'=+{sc}35'); F(f'Q{orow}', f'=+{sc}37'); F(f'R{orow}', f'=+{sc}50')
        F(f'S{orow}', f'=+{sc}4')
        F(f'T{orow}', f'=+{sc}10')
        ps = ['E','F','G','H','I'][i]
        s = SRC_COLS[i]
        F(f'U{orow}', (f"=IF('P&L'!{s}{PL['Market Cap (Rs Cr)']}=\"\",\"\",("
                        f"'P&L'!{s}{PL['Market Cap (Rs Cr)']}+'Balance Sheet'!{s}{BS['Debt securities']}+'Balance Sheet'!{s}{BS['Borrowings (other than debt securities)']}"
                        f"-'Balance Sheet'!{s}{BS['Cash and cash equivalents']}-'Balance Sheet'!{s}{BS['Bank balance other than cash']}-'Balance Sheet'!{s}{BS['Investments']})/{sc}37)"))
        F(f'V{orow}', f'=+{sc}17')

    # ---------------- H: Balance Sheet (Angel One's own Division III structure) ----------------
    L('H3', 'Equity and Liabilities', bold=True)
    bs_liab_rows = [
        ('H4', '  Equity share capital', 'Equity share capital'),
        ('H5', '  Other equity', 'Other equity'),
    ]
    for cellA, txt, key in bs_liab_rows:
        L(cellA, txt)
        r = cellA[1:]
        for c, s in zip(SUN_BS_COLS, SRC_COLS):
            F(f'{c}{r}', f"=+'Balance Sheet'!{s}{BS[key]}", fmt=NUM_SUN)
    L('H6', "Total Shareholders' funds", bold=True)
    for c in SUN_BS_COLS:
        F(f'{c}6', f'=+{c}4+{c}5')
    L('H7', '  Non-controlling interest')
    for c, s in zip(SUN_BS_COLS, SRC_COLS):
        F(f'{c}7', f"=+'Balance Sheet'!{s}{BS['Non-controlling interest']}")
    liab_rest = [
        ('H8', '  Debt securities', 'Debt securities'),
        ('H9', '  Borrowings (other than debt securities)', 'Borrowings (other than debt securities)'),
        ('H10', '  Lease liabilities', 'Lease liabilities'),
        ('H11', '  Trade payables', 'Trade payables'),
        ('H12', '  Other financial liabilities', 'Other financial liabilities'),
        ('H13', '  Current tax liabilities (net)', 'Current tax liabilities (net)'),
        ('H14', '  Provisions', 'Provisions'),
        ('H15', '  Deferred tax liabilities (net)', 'Deferred tax liabilities (net)'),
        ('H16', '  Other non-financial liabilities', 'Other non-financial liabilities'),
    ]
    for cellA, txt, key in liab_rest:
        L(cellA, txt)
        r = cellA[1:]
        for c, s in zip(SUN_BS_COLS, SRC_COLS):
            F(f'{c}{r}', f"=+'Balance Sheet'!{s}{BS[key]}")
    L('H17', 'Total Liabilities & Equity', bold=True)
    for c, s in zip(SUN_BS_COLS, SRC_COLS):
        F(f'{c}17', f"=+'Balance Sheet'!{s}{BS['TOTAL LIABILITIES & EQUITY']}")
    L('H18', 'Assets', bold=True)
    asset_rows = [
        ('H19', '  Cash and cash equivalents', 'Cash and cash equivalents'),
        ('H20', '  Bank balance other than cash', 'Bank balance other than cash'),
        ('H21', '  Trade receivables', 'Trade receivables'),
        ('H22', '  Loans (Client Funding / MTF book)', 'Loans (Client Funding / MTF book)'),
        ('H23', '  Investments', 'Investments'),
        ('H24', '  Other financial assets', 'Other financial assets'),
        ('H25', '  Current tax assets (net)', 'Current tax assets (net)'),
        ('H26', '  Deferred tax assets (net)', 'Deferred tax assets (net)'),
        ('H27', '  Investment property', 'Investment property'),
        ('H28', '  Property, plant & equipment', 'Property, plant & equipment'),
        ('H29', '  Right-of-use assets', 'Right-of-use assets'),
        ('H30', '  Capital work-in-progress', 'Capital work-in-progress'),
    ]
    for cellA, txt, key in asset_rows:
        L(cellA, txt)
        r = cellA[1:]
        for c, s in zip(SUN_BS_COLS, SRC_COLS):
            F(f'{c}{r}', f"=+'Balance Sheet'!{s}{BS[key]}")
    L('H31', '  Intangible assets (incl. under development)')
    for c, s in zip(SUN_BS_COLS, SRC_COLS):
        F(f'{c}31', f"=+'Balance Sheet'!{s}{BS['Intangible assets']}+'Balance Sheet'!{s}{BS['Intangible assets under development']}")
    L('H32', 'Total Assets', bold=True)
    for c, s in zip(SUN_BS_COLS, SRC_COLS):
        F(f'{c}32', f"=+'Balance Sheet'!{s}{BS['TOTAL ASSETS']}")

    # ---------------- A: Income Statement (cols A:F) ----------------
    L('A33', 'Income Statement (Rs Cr)', bold=True)
    L('H33', 'Cash flow Statement', bold=True)
    L('A34', 'Year End-March', bold=True)
    L('H34', 'Year End-March', bold=True)
    for c, y in zip(SUN_BS_COLS, SUN_YEARS):
        L(f'{c}34', y, bold=True)

    L('A35', 'Revenues'); [F(f'{c}35', f"=+'P&L'!{s}{PL['Total revenue from operations']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A36', 'Op. Expenses'); [F(f'{c}36', f'=+{c}35-{c}37') for c in SUN_COLS]
    L('A37', 'EBITDA'); [F(f'{c}37', f"=+'P&L'!{s}{PL['EBITDA (memo)']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A38', 'Other Income'); [F(f'{c}38', f"=+'P&L'!{s}{PL['Other income']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A39', 'Depreciation'); [F(f'{c}39', f"=+'P&L'!{s}{PL['Depreciation, amortisation & impairment']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A40', 'EBIT'); [F(f'{c}40', f'=+{c}37+{c}38-{c}39') for c in SUN_COLS]
    L('A41', 'Interest'); [F(f'{c}41', f"=+'P&L'!{s}{PL['Finance costs']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A42', 'Prov., Write offs'); [F(f'{c}42', f"=+'P&L'!{s}{PL['Impairment on financial instruments']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A43', 'PBT'); [F(f'{c}43', f'=+{c}40-{c}41-{c}42') for c in SUN_COLS]
    L('A44', 'Tax'); [F(f'{c}44', f"=+'P&L'!{s}{PL['Total income tax expense']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A45', 'PAT'); [F(f'{c}45', f'=+{c}43-{c}44') for c in SUN_COLS]
    L('A46', 'Minority (NIL - all consol. profit attributed to owners per Sch III note)'); [F(f'{c}46', 0) for c in SUN_COLS]
    L('A47', 'Prior Period Adj'); [F(f'{c}47', 0) for c in SUN_COLS]
    L('A48', 'Sh. of Associates'); [F(f'{c}48', f"=+'P&L'!{s}{PL['Share of profit/(loss) of associate']}") for c, s in zip(SUN_COLS, SRC_COLS)]
    L('A49', 'Ex. ordinary'); [F(f'{c}49', 0) for c in SUN_COLS]
    L('A50', 'Adj PAT', bold=True); [F(f'{c}50', f'=+{c}45+{c}46+{c}47+{c}48+{c}49') for c in SUN_COLS]
    L('A51', '\xa0Source: Company, Sunidhi Research')

    # ---------------- H: Cash Flow (derived analytically from BS deltas + P&L, all 5 cols) ----------------
    # NOTE: for FY25A/FY26A this is a DERIVED reconstruction for presentation consistency across all
    # 5 years -- it will not exactly tie to the audited CFO/CFI/CFF totals hardcoded on the main
    # "Cash Flow" tab for those same 2 years (see that tab's own Notes for the exact audited figures).
    L('H35', 'PBT'); [F(f'{c}35', f"=+'P&L'!{s}{PL['Profit before tax']}") for c, s in zip(SUN_BS_COLS, SRC_COLS)]
    L('H36', 'Depreciation'); [F(f'{c}36', f"=+'P&L'!{s}{PL['Depreciation, amortisation & impairment']}") for c, s in zip(SUN_BS_COLS, SRC_COLS)]
    L('H37', 'Interest Exp'); [F(f'{c}37', f"=+'P&L'!{s}{PL['Finance costs']}") for c, s in zip(SUN_BS_COLS, SRC_COLS)]
    L('H38', 'Others (non-cash: impairment less FV-change gain)')
    for c, s in zip(SUN_BS_COLS, SRC_COLS):
        F(f'{c}38', f"=+'P&L'!{s}{PL['Impairment on financial instruments']}-'P&L'!{s}{PL['Net gain on fair value changes']}")
    L('H39', 'CF before W.cap'); [F(f'{c}39', f'=+SUM({c}35:{c}38)') for c in SUN_BS_COLS]
    L('H40', 'Inc/dec in W.cap')
    for c, s, ps in zip(SUN_BS_COLS, SRC_COLS, ['E','F','G','H','I']):
        F(f'{c}40', (
            f"=-('Balance Sheet'!{s}{BS['Loans (Client Funding / MTF book)']}-'Balance Sheet'!{ps}{BS['Loans (Client Funding / MTF book)']})"
            f"-('Balance Sheet'!{s}{BS['Trade receivables']}-'Balance Sheet'!{ps}{BS['Trade receivables']})"
            f"-('Balance Sheet'!{s}{BS['Other financial assets']}-'Balance Sheet'!{ps}{BS['Other financial assets']})"
            f"-('Balance Sheet'!{s}{BS['Other non-financial assets']}-'Balance Sheet'!{ps}{BS['Other non-financial assets']})"
            f"+('Balance Sheet'!{s}{BS['Trade payables']}-'Balance Sheet'!{ps}{BS['Trade payables']})"
            f"+('Balance Sheet'!{s}{BS['Provisions']}-'Balance Sheet'!{ps}{BS['Provisions']})"
            f"+('Balance Sheet'!{s}{BS['Other financial liabilities']}-'Balance Sheet'!{ps}{BS['Other financial liabilities']})"
            f"+('Balance Sheet'!{s}{BS['Other non-financial liabilities']}-'Balance Sheet'!{ps}{BS['Other non-financial liabilities']})"))
    L('H41', 'Op CF after W.cap'); [F(f'{c}41', f'=+{c}39+{c}40') for c in SUN_BS_COLS]
    L('H42', 'Less Taxes'); [F(f'{c}42', f"=-'P&L'!{s}{PL['Total income tax expense']}") for c, s in zip(SUN_BS_COLS, SRC_COLS)]
    L('H43', 'Exceptional & Prior Period Adj'); [F(f'{c}43', 0) for c in SUN_BS_COLS]
    L('H44', 'Net CF From Operations', bold=True); [F(f'{c}44', f'=+{c}41+{c}42+{c}43') for c in SUN_BS_COLS]
    L('H45', 'Inc/(dec) in F.A + CWIP')
    for c, s, ps in zip(SUN_BS_COLS, SRC_COLS, ['E','F','G','H','I']):
        F(f'{c}45', (
            f"=-(('Balance Sheet'!{s}{BS['Property, plant & equipment']}-'Balance Sheet'!{ps}{BS['Property, plant & equipment']})"
            f"+('Balance Sheet'!{s}{BS['Right-of-use assets']}-'Balance Sheet'!{ps}{BS['Right-of-use assets']})"
            f"+('Balance Sheet'!{s}{BS['Capital work-in-progress']}-'Balance Sheet'!{ps}{BS['Capital work-in-progress']})"
            f"+('Balance Sheet'!{s}{BS['Intangible assets under development']}-'Balance Sheet'!{ps}{BS['Intangible assets under development']})"
            f"+('Balance Sheet'!{s}{BS['Intangible assets']}-'Balance Sheet'!{ps}{BS['Intangible assets']}))"))
    L('H46', 'Others (investments, bank deposits, invst. property)')
    for c, s, ps in zip(SUN_BS_COLS, SRC_COLS, ['E','F','G','H','I']):
        F(f'{c}46', (
            f"=-('Balance Sheet'!{s}{BS['Investments']}-'Balance Sheet'!{ps}{BS['Investments']})"
            f"-('Balance Sheet'!{s}{BS['Bank balance other than cash']}-'Balance Sheet'!{ps}{BS['Bank balance other than cash']})"
            f"-('Balance Sheet'!{s}{BS['Investment property']}-'Balance Sheet'!{ps}{BS['Investment property']})"))
    L('H47', 'CF from Invst Activities', bold=True); [F(f'{c}47', f'=+{c}45+{c}46') for c in SUN_BS_COLS]
    L('H48', 'Loan Raised/(repaid)')
    for c, s, ps in zip(SUN_BS_COLS, SRC_COLS, ['E','F','G','H','I']):
        F(f'{c}48', (f"=+('Balance Sheet'!{s}{BS['Debt securities']}-'Balance Sheet'!{ps}{BS['Debt securities']})"
                      f"+('Balance Sheet'!{s}{BS['Borrowings (other than debt securities)']}-'Balance Sheet'!{ps}{BS['Borrowings (other than debt securities)']})"))
    L('H49', 'Equity Raised')
    for c, s, ps in zip(SUN_BS_COLS, SRC_COLS, ['E','F','G','H','I']):
        F(f'{c}49', f"=+('Balance Sheet'!{s}{BS['Equity share capital']}-'Balance Sheet'!{ps}{BS['Equity share capital']})")
    L('H50', 'Dividend'); [F(f'{c}50', f"=-'P&L'!{s}{PL['Dividend paid (Rs Cr, cash basis)']}") for c, s in zip(SUN_BS_COLS, SRC_COLS)]
    L('H51', 'Others (lease movement, interest paid)')
    for c, s, ps in zip(SUN_BS_COLS, SRC_COLS, ['E','F','G','H','I']):
        F(f'{c}51', (f"=+('Balance Sheet'!{s}{BS['Lease liabilities']}-'Balance Sheet'!{ps}{BS['Lease liabilities']})"
                      f"-'P&L'!{s}{PL['Finance costs']}"))
    L('H52', 'CF from Fin Activities', bold=True); [F(f'{c}52', f'=+SUM({c}48:{c}51)') for c in SUN_BS_COLS]
    L('H53', 'Net inc /(dec) in cash', bold=True); [F(f'{c}53', f'=+{c}44+{c}47+{c}52') for c in SUN_BS_COLS]
    L('H54', 'Op. bal of cash')
    for c, s, ps in zip(SUN_BS_COLS, SRC_COLS, ['E','F','G','H','I']):
        F(f'{c}54', f"=+'Balance Sheet'!{ps}{BS['Cash and cash equivalents']}")
    L('H55', 'Cl. balance of cash', bold=True); [F(f'{c}55', f'=+{c}53+{c}54') for c in SUN_BS_COLS]
    L('H56', 'Cash Check (vs Balance Sheet -- see note on derived-history caveat above)')
    for c, s in zip(SUN_BS_COLS, SRC_COLS):
        cell = ws[f'{c}56']
        cell.value = f"=+{c}55-'Balance Sheet'!{s}{BS['Cash and cash equivalents']}"
        cell.number_format = NUM_SUN2
        cell.fill = PatternFill("solid", fgColor="FFFFFF00")
    ws['H56'].fill = PatternFill("solid", fgColor="FFFFFF00")
    L('H58', 'Bal. sheet check')
    for c in SUN_BS_COLS:
        cell = ws[f'{c}58']
        cell.value = f"=+{c}32-{c}17"
        cell.number_format = NUM_SUN2
        cell.fill = PatternFill("solid", fgColor="FFFFFF00")
    ws['H58'].fill = PatternFill("solid", fgColor="FFFFFF00")

    ws.freeze_panes = None
    return ws

ws_sunidhi = build_sunidhi()
print("Sunidhi tab built")

# Assumptions!CMP now links to the Sunidhi tab's own CMP input (single source of truth)
# CMP links to the SAME live Sunidhi!R14 price for every year, FY21A-FY29E -- this is the
# current price, not a historical one, so linking it uniformly across all columns lets the
# model show a trailing P/E / P/BV / Market Cap at TODAY's price against each year's actual
# EPS/BVPS, not just the forecast years.
for c in COLS:
    ws_ass[f"{c}{ar('Current Market Price - CMP (Rs)')}"] = "=+Sunidhi!R14"
print("Assumptions!CMP linked to Sunidhi!R14 for all years FY21A-FY29E")

# Put Sunidhi first in tab order
wb.move_sheet("Sunidhi", offset=-len(wb.sheetnames)+1)
print("Sheet order:", wb.sheetnames)

# ---------------------------------------------------------------------
# PRESERVE the user's manually-entered CMP (Sunidhi!R14) across rebuilds.
# This script regenerates the whole workbook from scratch every run, which
# would otherwise silently wipe out any live price the user typed into R14
# -- carry the existing file's R14 value forward before overwriting it.
# ---------------------------------------------------------------------
import os
if os.path.exists(OUT_PATH):
    try:
        old_wb = openpyxl.load_workbook(OUT_PATH, data_only=False)
        if "Sunidhi" in old_wb.sheetnames:
            old_cmp = old_wb["Sunidhi"]["R14"].value
            if isinstance(old_cmp, (int, float)):
                ws_sunidhi["R14"] = old_cmp
                print(f"Preserved existing Sunidhi!R14 CMP value: {old_cmp}")
    except Exception as e:
        print(f"Could not read existing CMP from {OUT_PATH} (leaving default): {e}")

wb.save(OUT_PATH)
print(f"Saved workbook to {OUT_PATH}")
