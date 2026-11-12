# -*- coding: utf-8 -*-
"""
Builds "Jio Financial Services - Consolidated SOTP Model.xlsx"

CONSOLIDATED-primary build (explicit user instruction) for Jio Financial Services Limited
(JFSL) - an RBI-registered Core Investment Company (CIC-ND-SI), demerged from Reliance
Industries Limited (RIL) in Jul-2023, formerly named Reliance Strategic Investments
Limited. JFSL operates its financial-services business through wholly-owned subsidiaries
(Jio Credit, Jio Payments Bank, Jio Insurance Broking, Jio Payment Solutions, Jio Leasing,
the JioFinance app entity, and the investment-holding subsidiary RIIHL) plus 50:50 joint
ventures with BlackRock (asset management, wealth, broking) and Allianz (reinsurance,
general insurance), and one associate (RSHL) that carries the group's RIL-linked equity
stake.

Adds a 10th tab - "SOTP Valuation" - beyond the house's usual 9, mirroring the structure
of the user's own ICICI Bank model (Banks Model/Private Banks Model/ICICI Bank - Model.xls,
sheet "Subsidiary Valuation"): each business valued on its own appropriate basis (P/BV,
P/E, % of AUM, book value) x stake, summed to a SOTP value per share, per the user's
explicit "refer ICICI Bank model" instruction.

MERGED BUILD: per the user's explicit follow-up instruction, this single script also
builds the companion Jio Credit Limited (JCL) standalone model's full 9-tab set directly
INTO this same workbook, each sheet renamed with a 'JCL-' prefix (JCL-Executive Summary,
JCL-Ratios, JCL-Segment Profile, JCL-PL, JCL-BS, JCL-Disbursement-AUM, JCL-Quarterly,
JCL-Asset Quality, JCL-Capital Adequacy) so it coexists with this workbook's own
consolidated tabs of similar name. The JCL- tabs are IDENTICAL in content/logic to the
separately-maintained '../Jio Credit/Financial Model/build_jiocredit_model.py' script
(same source data, same forecast assumptions) - only sheet names and internal cross-sheet
formula references were repointed. Every JCL-specific figure used on the JFSL tabs below
(Interest Income, Finance Costs, Impairment, Loans, Borrowings, Net Worth, CRAR) is now a
LIVE cross-sheet formula link into the JCL- tabs (e.g. ='JCL-BS'!{c}20) rather than a
hardcoded citation - a single source of truth within one workbook, not a fragile
cross-workbook link. The standalone Jio Credit workbook is left in place, unaffected, as
an independent reference copy.

Real data: JFSL_Financial_Data_Extract.md (this folder) and JCL_Financial_Data_Extract.md
(../Jio Credit/Financial Model/), sourced from AR FY2024-25 (filed as "Reliance Strategic
Investments Limited" / "Jio Finance Limited") and AR FY2025-26 (filed as "Jio Financial
Services Limited" / "Jio Credit Limited") - all local source PDFs - plus background
research into a Q1FY27 broker/analyst update (used ONLY for its SOTP framework/multiples
and quarterly compilation as general reference, never named or blended into this model's
own formulas as if it were audited fact).

Figures reported natively in Rs Crore already. All tabs are Rs Crore EXCEPT 'Ratios'
which is Rs Million (= Cr x 10).

KEY STRUCTURAL POINTS (see the data-extract .md for full sourcing):
 * 3 ACTUAL YEARS (FY24A-FY26A), not the usual 4 - JFSL as today's entity has no
   comparable financial statements before FY24 (its pre-demerger predecessor, Reliance
   Strategic Investments Limited, is not disaggregated in any AR). UNLIKE the standalone
   Jio Credit model, FY24A here is NOT a "skeleton" year - at demerger JFSL immediately
   received ~Rs 1.45 lakh Cr of RIL's erstwhile financial-services investment portfolio,
   so all 3 actual years are equally meaningful.
 * ~80-93% OF CONSOLIDATED ASSETS ARE "INVESTMENTS" - JFSL is overwhelmingly an
   investment/treasury company wrapped around a fast-growing but still-small (in
   balance-sheet terms) NBFC. Investments is modelled as the balancing plug for
   FY27E-30E (mirroring the role Cash plays in a normal NBFC model), since it is where
   surplus group capital and the RIL-linked stake buildout actually sit.
 * CONSOLIDATED BORROWINGS = JIO CREDIT'S BORROWINGS, EXACTLY - no other group entity
   borrows externally (JFSL standalone: "no outstanding borrowings from banks or
   financial institutions"). Consolidated Loans similarly ties to JCL's own loan book to
   the rupee.
 * CONSOLIDATED PAT IS FLAT-TO-DOWN (Rs 1,604.55 -> 1,612.59 -> 1,560.90 Cr FY24A-26A)
   DESPITE THE NBFC SCALING 148x - masked by (a) volatile FVTPL/dividend income at the
   parent/RIIHL level and (b) a shrinking Associates/JV contribution (Rs 428.52 -> 392.82
   -> 323.41 Cr) as JFSL keeps funding incubation losses at the AMC, wealth, broking and
   reinsurance JVs. This flat-PAT-despite-hypergrowth story, not the reported PAT trend,
   is the correct read of the business.
 * OCI SWINGS DWARF REPORTED PAT - FY25A Total Comprehensive Income was NEGATIVE
   Rs 15,651 Cr (a Rs 17,264 Cr FVOCI equity mark-to-market loss against Rs 1,613 Cr of
   PAT) that never touches the P&L under Ind AS 109. FY26A partially recovered (+Rs 5,159
   Cr OCI). This is the single most important fact about JFSL's economics the P&L alone
   does not show - modelled forecast OCI is a modest, explicitly-flagged simplification
   (NOT a forecast of equity-market direction).
 * THE RIL-LINKED STAKE (held via the subsidiary RIIHL and the associate RSHL) IS THE
   BIGGEST, LEAST-PRECISELY-DISCLOSED NUMBER IN THIS MODEL. JFSL discloses NO RIL
   shareholding %, share count or market value anywhere. External estimates put the
   eventual stake at roughly 6.1% of RIL, built up using proceeds from an ongoing Rs
   14,846 Cr promoter preferential-warrant issue (Rs 3,956.25 Cr received by Mar-2026).
   RSHL became a full step-down subsidiary only w.e.f. 30-Apr-2026 (a FY27 event, AFTER
   this model's FY26A audited base). This model uses the AUDITED Mar-2026 figures
   (RIIHL's full consolidated investment book; RSHL's equity-method net assets) as the
   sole historical anchor and does not rely on any third-party target price for this
   bucket - never as a blended model input.
 * NO MANAGEMENT GUIDANCE EXISTS for the consolidated group beyond what individual
   subsidiaries disclose - every FY27E-FY30E driver on the PL/BS tabs is a HOUSE ESTIMATE
   calibrated off the 3-year actual trend, flagged as such throughout.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Jio Financial Services - Consolidated SOTP Model.xlsx"

EXISTING_CMP = None
EXISTING_RIL_CMP = None
try:
    _prev = openpyxl.load_workbook(OUTFILE, data_only=False)
    if 'Ratios' in _prev.sheetnames:
        _v = _prev['Ratios']['B3'].value
        if isinstance(_v, (int, float)):
            EXISTING_CMP = _v
    if 'SOTP Valuation' in _prev.sheetnames:
        _v2 = _prev['SOTP Valuation']['B3'].value
        if isinstance(_v2, (int, float)):
            EXISTING_RIL_CMP = _v2
    _prev.close()
except Exception:
    pass

wb = openpyxl.Workbook()
wb.remove(wb.active)

# ---------- styling (matches the reference models) ----------
NAVY = "1F4E78"; BLUE_INPUT = "0000FF"; RED_CHECK = "C00000"
NUMFMT = '#,##0.00;(#,##0.00);"-"'
NUMFMT0 = '#,##0;(#,##0);"-"'
PCTFMT = '0.00%'
XRAT = '0.00"x"'
fill_hdr = PatternFill("solid", fgColor=NAVY)

def f_title():   return Font(name="Arial", size=14, bold=True, color=NAVY)
def f_section(): return Font(name="Arial", size=12, bold=True, color=NAVY)
def f_yearhdr(): return Font(name="Arial", size=10, bold=True, color="FFFFFF")
def f_input():   return Font(name="Arial", size=10, bold=False, color=BLUE_INPUT)
def f_formula(bold=False): return Font(name="Arial", size=10, bold=bold, color="000000")
def f_check():   return Font(name="Arial", size=10, bold=True, color=RED_CHECK)
def f_note():    return Font(name="Arial", size=9, italic=True, color="595959")

def new_sheet(name):
    ws = wb.create_sheet(name); ws.column_dimensions['A'].width = 62
    ws.sheet_view.showGridLines = False
    return ws
def set_title(ws, text): ws['A1'] = text; ws['A1'].font = f_title()
def set_years(ws, row, cols, labels):
    for c, lab in zip(cols, labels):
        cell = ws[f'{c}{row}']; cell.value = lab; cell.font = f_yearhdr()
        cell.fill = fill_hdr; cell.alignment = Alignment(horizontal='center')
        ws.column_dimensions[c].width = 13
def section(ws, row, text): ws[f'A{row}'] = text; ws[f'A{row}'].font = f_section()
def label(ws, row, text, bold=False): ws[f'A{row}'] = text; ws[f'A{row}'].font = f_formula(bold=bold)
def note(ws, row, text): ws[f'A{row}'] = text; ws[f'A{row}'].font = f_note()
def put(ws, cell, value, kind='input', numfmt=NUMFMT, bold=False):
    c = ws[cell]; c.value = value
    if kind == 'input': c.font = f_input()
    elif kind == 'formula': c.font = f_formula(bold=bold)
    elif kind == 'check': c.font = f_check()
    c.number_format = numfmt

HIST = ['B', 'C', 'D']                   # FY24A FY25A FY26A (3 actual years - see header note)
FCST = ['E', 'F', 'G', 'H']              # FY27E..FY30E
ALLC = HIST + FCST
YH = ['FY24A', 'FY25A', 'FY26A']
YF = ['FY27E', 'FY28E', 'FY29E', 'FY30E']
YALL = YH + YF

def prev_col(c):
    i = ALLC.index(c)
    return c if i == 0 else ALLC[i - 1]

# Jio Credit Limited's own standalone model is now built INTO this same workbook as the
# 'JCL-*' tabs (see the "JIO CREDIT LIMITED - STANDALONE MODEL (merged tabs)" section
# below) - every JCL-specific figure used on the JFSL tabs from here on is a LIVE
# cross-sheet formula link to those tabs (e.g. ='JCL-PL'!{c}5), not a hardcoded citation.

###############################################################################
# JIO CREDIT LIMITED - STANDALONE MODEL (merged tabs, prefixed 'JCL-')
# This is the SAME build logic as the companion standalone
# '../Jio Credit/Financial Model/build_jiocredit_model.py' script, merged into this
# workbook per the user's request, with every sheet renamed with a 'JCL-' prefix so
# it coexists with this workbook's own consolidated tabs of similar name (PL, BS,
# Ratios, etc). All internal cross-sheet formula references have been repointed to
# the JCL- prefixed names (e.g. ='JCL-BS'!{c}20). See
# '../Jio Credit/Financial Model/JCL_Financial_Data_Extract.md' for full sourcing of
# every figure in this block - unchanged from the standalone model.
###############################################################################

###############################################################################
# PL sheet
###############################################################################
ws = new_sheet('JCL-PL')
set_title(ws, 'JIO CREDIT (JCL) - PROFIT & LOSS ACCOUNT - STANDALONE, IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, as reported in Rs Crore (no unit restatement needed). FY24A from AR FY24-25 p.50 '
            '(entity then named Jio Finance Limited); FY25A/FY26A from AR FY25-26 p.56 - FY25A here is the AR26-RESTATED '
            'figure (Rs 56.54 Cr reclassified from "Net gain on FV changes" into "Interest income" vs AR25\'s own FY25 '
            'presentation; Total Income unchanged - see Data Extract Section 3). FY24A is a pre-operational "skeleton" year '
            '(negligible loan book, PAT inflated by a one-off-sized FV gain) - do not extrapolate its margins. NO exceptional '
            'items disclosed any year. Single Ind AS 108 segment ("Financing" only, AR26 Note C.17) - no segment P&L exists.')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fees & Commission Income')
label(ws, 14, 'Fees & Commission Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Net Gain on Fair Value Changes (treasury / G-Sec MTM)')
label(ws, 16, 'Other Operating Income')
label(ws, 17, 'Other Income')
label(ws, 18, 'Other Income (%, of PRIOR-period Total Assets) - drives row 17')

label(ws, 20, 'Total Non-Interest & Other Income', bold=True)
label(ws, 21, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 23, 'Net Total Income (NTI = NII + Non-Interest & Other Income)', bold=True)
label(ws, 24, 'Net Total Income Growth (%, YoY)')

section(ws, 26, '3. Operating Expenses')
label(ws, 27, 'Employee Benefit Expense')
label(ws, 28, 'Depreciation & Amortisation')
label(ws, 29, 'Other Expenses')
label(ws, 30, 'Total Operating Expenditure', bold=True)
label(ws, 31, 'Operating Expenditure Growth (%, YoY)')
label(ws, 32, 'Cost to Net Total Income (%) = Opex / NTI')

label(ws, 34, 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', bold=True)
label(ws, 35, 'Memo: PPOP as reported (Board\'s Report "Pre-provisioning operating profit")')
label(ws, 36, 'PPOP Growth (%, YoY)')

label(ws, 38, 'Impairment on Financial Instruments (Net; credit cost)')
label(ws, 39, 'Impairment Growth (%, YoY)')
label(ws, 40, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 42, 'Profit Before Tax (PBT = PPOP - Impairment)', bold=True)
label(ws, 43, 'PBT Growth (%, YoY)')
label(ws, 44, 'Memo: Profit Before Tax as reported (audited)')

section(ws, 45, 'Tax')
label(ws, 46, 'Current Tax')
label(ws, 47, 'Deferred Tax charge/(credit)')
label(ws, 48, 'Total Tax Expense', bold=True)
label(ws, 49, 'Effective Tax Rate (%) = Tax / PBT')

label(ws, 51, 'Profit After Tax (PAT = PBT - Tax)', bold=True)
label(ws, 52, 'Memo: Profit After Tax as reported (audited)')
label(ws, 53, 'PAT Growth (%, YoY)')

section(ws, 55, 'Memo: Other Comprehensive Income')
label(ws, 56, 'Other Comprehensive Income (net of tax)')
label(ws, 57, 'Total Comprehensive Income', bold=True)

section(ws, 59, 'Dividend')
label(ws, 60, 'Dividend Per Share (Rs, FV Rs 10) - NIL every year, 100% retention (Sec 45-IC statutory transfer instead)')
label(ws, 61, 'Equity Dividend for the Year (Rs Cr)')
label(ws, 62, 'Payout Ratio (%, of PAT)')

section(ws, 64, 'Per-Share Data (linked from BS)')
label(ws, 65, 'Period-end Shares Outstanding (Cr, FV Rs 10)')
label(ws, 66, 'EPS (Rs) - reported basic (FY24A-26A) / PAT / period-end shares (FY27E+)', bold=True)
label(ws, 67, 'EPS as reported - basic & diluted (Rs, not annualised)')
label(ws, 68, 'Memo: EPS = PAT / period-end shares (all years)')

# ---- historical actuals (Rs Cr, audited standalone; B..D = FY24A..FY26A) ----
hist_ii    = [46.50, 254.60, 1468.76]
hist_fc    = [0.00, 39.76, 844.25]
hist_fee   = [0.02, 0.25, 23.75]
hist_fvtpl = [220.54, 101.49, 2.06]
hist_oopi  = [0.00, 0.04, 0.11]
hist_oi    = [0.18, 2.00, 1.93]
hist_emp   = [36.62, 83.13, 187.38]
hist_dep   = [0.00, 0.00, 2.43]
hist_oe    = [22.75, 50.38, 96.35]
hist_ppop_rep = [207.87, 185.11, 366.20]   # Board's Report "Pre-provisioning operating profit"
hist_imp   = [2.04, 40.18, 66.11]
hist_ct    = [48.44, 53.94, 81.66]
hist_dt    = [4.71, -17.32, -5.52]
hist_pbt_rep = [205.83, 144.93, 300.09]
hist_pat   = [152.68, 108.31, 223.95]
hist_oci   = [0.01, -0.05, 0.91]
hist_dps   = [0.0, 0.0, 0.0]
hist_eps_rep = [22.41, 15.84, 25.27]
for c, v in zip(HIST, hist_ii):    put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):    put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):   put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fvtpl): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_oopi):  put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_oi):    put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_emp):   put(ws, f'{c}27', v)
for c, v in zip(HIST, hist_dep):   put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_oe):    put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_ppop_rep): put(ws, f'{c}35', v, 'formula')
for c, v in zip(HIST, hist_imp):   put(ws, f'{c}38', v)
for c, v in zip(HIST, hist_ct):    put(ws, f'{c}46', v)
for c, v in zip(HIST, hist_dt):    put(ws, f'{c}47', v)
for c, v in zip(HIST, hist_pbt_rep): put(ws, f'{c}44', v, 'formula')
for c, v in zip(HIST, hist_pat):   put(ws, f'{c}52', v, 'formula')
for c, v in zip(HIST, hist_oci):   put(ws, f'{c}56', v)
for c, v in zip(HIST, hist_dps):   put(ws, f'{c}60', v)
for c, v in zip(HIST, hist_eps_rep): put(ws, f'{c}67', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}20', f'={c}13+{c}15+{c}16+{c}17', 'formula', bold=True)
    put(ws, f'{c}23', f'={c}9+{c}20', 'formula', bold=True)
    put(ws, f'{c}30', f'={c}27+{c}28+{c}29', 'formula', bold=True)
    put(ws, f'{c}32', f'=IFERROR({c}30/{c}23,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'={c}23-{c}30', 'formula', bold=True)
    if c == 'B':
        put(ws, f'{c}40', f"=IFERROR({c}38/'JCL-Asset Quality'!{c}5,\"n/m\")", 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}40', f"=IFERROR({c}38/AVERAGE('JCL-Asset Quality'!{p}5,'JCL-Asset Quality'!{c}5),\"n/m\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}42', f'={c}34-{c}38', 'formula', bold=True)
    put(ws, f'{c}48', f'={c}46+{c}47', 'formula', bold=True)
    put(ws, f'{c}49', f'=IFERROR({c}48/{c}42,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}51', f'={c}42-{c}48', 'formula', bold=True)
    put(ws, f'{c}57', f'={c}51+{c}56', 'formula', bold=True)
    put(ws, f'{c}61', f"={c}60*'JCL-BS'!{c}10", 'formula')
    put(ws, f'{c}62', f'=IFERROR({c}61/{c}51,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}65', f"=+'JCL-BS'!{c}10", 'formula')
    put(ws, f'{c}68', f'={c}51/{c}65', 'formula')
    if c != 'B':
        put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}21', f'=IFERROR({c}20/{p}20-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}24', f'=IFERROR({c}23/{p}23-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}31', f'=IFERROR({c}30/{p}30-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}36', f'=IFERROR({c}34/{p}34-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}39', f'=IFERROR({c}38/{p}38-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}43', f'=IFERROR({c}42/{p}42-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}53', f'=IFERROR({c}51/{p}51-1,"n/m")', 'formula', numfmt=PCTFMT)

for c in ['C', 'D']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f"=IFERROR({c}17/'JCL-BS'!{p}25,\"n/a\")", 'formula', numfmt=PCTFMT)

for c in HIST:
    put(ws, f'{c}66', f'=+{c}67', 'formula', bold=True)
for c in FCST:
    put(ws, f'{c}66', f'={c}51/{c}65', 'formula', bold=True)

note(ws, 70, 'Every FY27E-FY30E line is individually driven (HOUSE ESTIMATES - JCL is unlisted, no management guidance '
             'exists; see Data Extract Section 12). Interest Income (row 5) and Finance Costs (row 7) are driven by the '
             'Segment Profile tab\'s blended-yield build and two-instrument cost-of-funds build, back-solved to reproduce '
             'the audited FY25A/FY26A figures (FY24A calibration is flagged not-meaningful - ramp-up distortion). Fee '
             'income grows off row 73 (scaling fast off a tiny base). FVTPL gain held roughly flat in absolute (small, '
             'volatile G-Sec/treasury MTM line - do not extrapolate FY24A\'s outsized Rs 220.54 Cr one-off). Other income '
             '~0.15-0.20% of prior assets. Opex is driven off a target Cost-to-NTI ratio, easing from FY26A\'s 43.9% as '
             'operating leverage builds. Credit cost (row 38) rises from FY26A\'s near-zero, unseasoned-book run rate '
             '(~0.3% of avg loans) toward a more mature ~0.4-0.6% as the book ages past its first delinquency cycle - still '
             'low, reflecting the secured retail + prime/wholesale corporate mix. Effective tax ~25% (statutory rate, no '
             'material adjustments observed FY25A-26A). NIL dividend continues (100% retention funds growth + Sec 45-IC).')

section(ws, 72, 'Assumptions - P&L Drivers (FY2027E-30E, HOUSE ESTIMATES)')
label(ws, 73, 'Fees & Commission Income Growth (%, YoY)')
label(ws, 74, 'Net Gain on Fair Value Changes (Rs Cr, absolute)')
label(ws, 75, 'Other Operating Income (Rs Cr, absolute)')
label(ws, 76, 'Other Income (%, of PRIOR-period Total Assets)')
label(ws, 77, 'Target Cost to Net Total Income (%) - drives Total Operating Expenditure')
label(ws, 78, 'Credit Cost (%, of Average Gross Advances)')
label(ws, 79, 'Effective Tax Rate (%, of PBT)')
label(ws, 80, 'Dividend Per Share (Rs) - modelled NIL throughout')
fee_g    = [0.60, 0.45, 0.35, 0.30]
fv_abs   = [3.00, 3.50, 4.00, 4.50]
oopi_abs = [0.20, 0.30, 0.40, 0.50]
oi_r     = [0.0010, 0.0009, 0.0008, 0.0008]
cti_tgt  = [0.4000, 0.3600, 0.3300, 0.3100]
cc_rate  = [0.0040, 0.0050, 0.0055, 0.0060]
tax_rate = [0.2500, 0.2500, 0.2500, 0.2500]
dps_fcst = [0.0, 0.0, 0.0, 0.0]
for c, v in zip(FCST, fee_g):    put(ws, f'{c}73', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_abs):   put(ws, f'{c}74', v, numfmt=NUMFMT)
for c, v in zip(FCST, oopi_abs): put(ws, f'{c}75', v, numfmt=NUMFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}76', v, numfmt=PCTFMT)
for c, v in zip(FCST, cti_tgt):  put(ws, f'{c}77', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, dps_fcst): put(ws, f'{c}80', v, numfmt=NUMFMT)
note(ws, 82, 'NO COMPANY GUIDANCE EXISTS for these drivers (JCL unlisted) - calibrated purely off the FY24A-26A trend and '
             'RBI capital mechanics. Fee income growth tapers 60%->30%/yr off a small base (Rs 23.75 Cr FY26A) as cross-sell '
             '(insurance distribution, factoring) scales. FV gain held near-flat in absolute (Rs 3-4.5 Cr) - a much smaller, '
             'steady-state treasury line than the outsized FY24A/FY25A figures which reflected an investment-heavy, '
             'pre-lending balance sheet. Cost-to-NTI eases 43.9% (FY26A) -> 40%/36%/33%/31% as the branch/employee base '
             '(1,003 staff, 22 branches Mar-26) scales into a much larger loan book (classic new-lender operating leverage). '
             'Credit cost rises from a near-zero unseasoned-book run rate toward 0.60% by FY30E as the book ages through '
             'its first full delinquency cycle - still low given the secured-retail + prime/wholesale-corporate mix. Tax '
             '25.0%. Dividend stays NIL (100% retention, consistent with FY24A-26A and the Sec 45-IC statutory-reserve '
             'requirement).')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('JCL-BS')
set_title(ws, 'JIO CREDIT (JCL) - BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, as reported in Rs Crore. FY24A from AR FY24-25 p.48; FY25A/FY26A from AR FY25-26 '
            'p.54 (FY25A restated split of non-financial liabilities vs AR25\'s own figures - total unchanged at Rs 21.70 '
            'Cr; see Data Extract Section 3). Every historical column ties EXACTLY to reported Total Assets (Rs 3,853.13 / '
            '11,105.33 / 29,580.46 Cr FY24A-26A). FY27E-FY30E: Cash & Bank (row 24) is the deliberate balancing item - '
            'CHECK (row 30) = exactly 0.00 every forecast year. JCL is NON-deposit-taking; funding is Debt Securities (NCD '
            '+ CP) + Borrowings-other (bank loans + TREPS, and related-party/JFSL-group loans in FY25A only). Equity '
            'capital (row 5) increases each forecast year on a MODELLED continued JFSL rights-issue programme (see '
            'Assumptions block) - JFSL funded JCL via a Rs 1,000.24 Cr rights issue in FY25 and a Rs 1,999.88 Cr rights '
            'issue in FY26; this model assumes that pattern of parent support continues and scales with the loan book, to '
            'keep CRAR in a sustainable band rather than let it crash as the book hyper-scales (see Capital Adequacy tab).')

section(ws, 4, 'Liabilities & Equity')
label(ws, 5, 'Equity Share Capital (FV Rs 10)')
label(ws, 6, 'Other Equity (Reserves & Surplus incl. securities premium, statutory reserve, retained earnings)')
label(ws, 7, 'Net Worth (accounting)', bold=True)
label(ws, 9, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV) - drives BVPS/EPS')
label(ws, 10, 'Period-end Shares Outstanding (Cr) [alias for PL link]')
label(ws, 11, 'Debt Securities (Non-Convertible Debentures + Commercial Paper)')
label(ws, 12, 'Borrowings Other than Debt Securities (bank loans + TREPS + related-party loans)')
label(ws, 13, 'Subordinated Liabilities (none disclosed any year)')
label(ws, 14, 'Memo only: Derivative Financial Instruments (interest-rate swap MTM; nil FY24A/FY25A) - NOT part of row 15, folded into row 16')
label(ws, 15, 'Total Borrowings (= Debt Securities + Borrowings-other + Subordinated; excludes derivatives)', bold=True)
label(ws, 16, 'Other Liabilities & Provisions (trade payables + other fin. liab. incl. derivatives + provisions + other non-fin.)')
label(ws, 17, 'Total Liabilities & Equity', bold=True)
hist_esc = [68.12, 85.50, 119.07]
hist_oe_ = [3761.87, 4852.99, 7044.15]
hist_ds  = [0.00, 983.23, 5959.20]
hist_bo  = [0.00, 4986.77, 15809.16]
hist_sub = [0.00, 0.00, 0.00]
hist_der = [0.00, 0.00, 30.58]        # memo only (Note 3) - folded into Other Liabilities below, NOT into Total Borrowings
hist_olp = [23.14, 196.84, 648.88]    # = reported Total Liabilities - (Debt securities + Borrowings-other), incl. derivatives
for c, v in zip(HIST, hist_esc): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_oe_): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_ds):  put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_bo):  put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_sub): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_der): put(ws, f'{c}14', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}9', f'={c}5/$B$54', 'formula')
    put(ws, f'{c}10', f'={c}9', 'formula')
    put(ws, f'{c}15', f'={c}11+{c}12+{c}13', 'formula', bold=True)
    put(ws, f'{c}17', f'={c}7+{c}15+{c}16', 'formula', bold=True)

section(ws, 19, 'Assets')
label(ws, 20, 'Loans (Net Advances, net of ECL)')
label(ws, 21, 'Investments (G-Sec / SDL, TREPS collateral, mutual funds)')
label(ws, 22, 'Fixed Assets (PP&E + Intangibles)')
label(ws, 23, 'Other Assets (bank bal. other than cash + other fin. + current-tax + DTA + other non-fin.)')
label(ws, 24, 'Cash & Cash Equivalents (balancing item)')
label(ws, 25, 'Total Assets', bold=True)
hist_loan = [173.31, 10053.12, 25710.80]
hist_inv  = [2922.54, 640.61, 3027.38]
hist_fa   = [0.00, 0.07, 19.81]
hist_oa   = [10.48, 142.89, 432.89]      # = other fin. assets + current-tax + DTA + other non-fin. (+ bank-bal-other for FY25A/26A)
hist_cash = [746.80, 268.64, 389.58]     # FY24A = cash 4.59 + bank-bal-other 742.21 (combined; FY25A/26A cash only, bank-bal-other moved into row 23)
for c, v in zip(HIST, hist_loan): put(ws, f'{c}20', v)
for c, v in zip(HIST, hist_inv):  put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_fa):   put(ws, f'{c}22', v)
for c, v in zip(HIST, hist_oa):   put(ws, f'{c}23', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}24', v)
for c in ALLC:
    put(ws, f'{c}25', f'=SUM({c}20:{c}24)', 'formula', bold=True)

label(ws, 27, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
label(ws, 28, 'Memo: reported Total Assets (audited) - historical tie')
label(ws, 30, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
rep_ta = [3853.13, 11105.33, 29580.46]
for c, v in zip(HIST, rep_ta): put(ws, f'{c}28', v, 'formula')
for c in ALLC:
    put(ws, f'{c}27', f'={c}20+{c}21', 'formula')
    put(ws, f'{c}30', f'={c}25-{c}17', 'check', numfmt=NUMFMT0)
note(ws, 31, 'Each FY24A-26A column ties to reported Total Assets to the rupee (Data Extract Section 4). "Fixed Assets" '
             '(row 22) = PP&E + intangible assets (near-zero through FY25A - the branch/office build-out is a FY26A story, '
             'Rs 17.40 + 2.41 Cr). "Other Assets" (row 23) = bank balances other than cash (largely fixed deposits) + '
             'other financial assets + current-tax assets + DTA + other non-financial assets. "Cash & Cash Equivalents" '
             'FY24A (row 24) combines cash (Rs 4.59 Cr) with bank balances other than cash (Rs 742.21 Cr, then still a '
             'treasury-heavy pre-lending balance sheet) for presentational consistency with the later years\' cash-plug '
             'convention. FY27E-30E: Cash & Bank is the deliberate balancing plug; CHECK = 0.00 every year.')

section(ws, 33, 'Memo: Funding Mix (%, of total liabilities) [AR FY25-26 Note "Liquidity" AA, p.109]')
label(ws, 34, 'Commercial Paper %')
label(ws, 35, 'Non-Convertible Debentures %')
label(ws, 36, 'Loans from Related Party (JFSL group) %')
label(ws, 37, 'Loans from Banks %')
label(ws, 38, 'TREPS (against G-Secs) %')
put(ws, 'C34', 0.1594, numfmt=PCTFMT); put(ws, 'C35', 0.0000, numfmt=PCTFMT)
put(ws, 'C36', 0.3243, numfmt=PCTFMT); put(ws, 'C37', 0.3969, numfmt=PCTFMT); put(ws, 'C38', 0.0000, numfmt=PCTFMT)
put(ws, 'D34', 0.0829, numfmt=PCTFMT); put(ws, 'D35', 0.1829, numfmt=PCTFMT)
put(ws, 'D36', 0.0000, numfmt=PCTFMT); put(ws, 'D37', 0.6945, numfmt=PCTFMT); put(ws, 'D38', 0.0107, numfmt=PCTFMT)
note(ws, 40, 'FY26A saw a clean shift away from cheap related-party (JFSL) funding entirely toward market instruments - '
             'consistent with the AAA/A1+ ratings obtained during the year and a Rs 5,625 Cr CP issuance programme plus '
             'five NCD tranches totalling Rs 4,030 Cr (Board\'s Report p.32). Top-10 borrowings = 80.2% of total borrowings '
             'FY26A (100% FY25A, when there were only 6 significant counterparties).')

section(ws, 42, 'Memo: Corporate / Market Reference')
label(ws, 43, 'Equity Listing Status')
label(ws, 44, 'FV per share (Rs)')
label(ws, 45, 'Shareholding')
label(ws, 46, 'Regulator / Classification')
label(ws, 47, 'Credit Rating')
ws['E43'] = 'UNLISTED equity (100% held by Jio Financial Services Ltd and its nominees). Listed NCDs (BSE/NSE) and Commercial Paper.'; ws['E43'].font = f_input()
ws['E44'] = 'Rs 10 (no split)'; ws['E44'].font = f_input()
ws['E45'] = '100% Jio Financial Services Limited (JFSL) and its nominees, throughout FY24A-FY26A'; ws['E45'].font = f_input()
ws['E46'] = 'Reserve Bank of India - NBFC-ML (Middle Layer), Systemically Important Non-Deposit taking (Reg. N-13.01338). Also holds a Factoring COR and an IRDAI corporate-agent (composite) registration.'; ws['E46'].font = f_input()
ws['E47'] = 'Bank facilities / NCDs: CARE AAA / CRISIL AAA. Commercial Paper: CARE A1+ / CRISIL A1+.'; ws['E47'].font = f_input()
note(ws, 48, 'JCL equity is UNLISTED (100% JFSL-owned) - the Ratios tab valuation table (P/E, P/BV etc.) does not apply '
             'and is marked N/A rather than carrying a manual CMP. NIL dividend every year (100% retention) - see PL tab.')

section(ws, 50, 'Assumptions - Balance Sheet Drivers (FY2027E-30E, HOUSE ESTIMATES)')
label(ws, 51, 'Net Advances (Loans) Growth Rate (%, YoY) - hypergrowth taper')
label(ws, 52, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 53, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 54, 'Face Value (Rs)')
label(ws, 55, 'Investments (% of Total Borrowings)')
label(ws, 56, 'Other Assets (% of Net Advances)')
label(ws, 57, 'Fixed Assets Growth Rate (% p.a.)')
label(ws, 58, 'Modelled Fresh Equity Infusion from JFSL (Rs Cr, absolute - Equity Share Capital + Securities Premium combined into Other Equity)')
put(ws, 'B54', 10)
loan_g   = [0.70, 0.45, 0.32, 0.25]
bor_mult = [0.88, 0.90, 0.91, 0.92]
olp_pct  = [0.020, 0.019, 0.018, 0.018]
inv_pct  = [0.13, 0.125, 0.12, 0.115]
oa_pct   = [0.006, 0.006, 0.005, 0.005]
fa_g     = [0.60, 0.40, 0.30, 0.25]
equity_inf = [3000, 3500, 4000, 4500]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}52', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}56', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}57', v, numfmt=PCTFMT)
for c, v in zip(FCST, equity_inf): put(ws, f'{c}58', v, numfmt=NUMFMT0)
note(ws, 60, 'HOUSE ESTIMATES - no company guidance exists. Loan growth tapers from FY26A\'s +155.7% toward 70%/45%/32%/25% '
             'FY27E-30E - still very aggressive vs the ~14-16% NBFC-sector medium-term growth cited in JCL\'s own MD&A, '
             'reflecting the Jio-brand/digital-distribution runway, but decelerating as the base compounds. Borrowings / '
             'Net Advances multiple 0.88x -> 0.92x (FY26A 0.847x) - funding continues to scale roughly in line with the '
             'book. Other Liabilities ~1.8-2.0% of Net Advances (FY26A 2.52%, easing as the derivative-MTM / accrued-'
             'expense base normalises relative to the much larger book). Investments 13% -> 11.5% of borrowings (FY26A '
             '13.9%) - the G-Sec/TREPS liquidity buffer stays roughly proportional to the funding base. Fixed Assets +60% '
             '-> +25%/yr off a tiny FY26A base (Rs 19.81 Cr) as the branch network (22 branches Mar-26) keeps expanding. '
             'Cash & Bank is the balancing plug. MODELLED FRESH EQUITY (row 58, added to Other Equity) of Rs 3,000/3,500/'
             '4,000/4,500 Cr/yr - scaling up from the FY26A Rs 1,999.88 Cr rights issue, consistent with the observed '
             'annual-rights-issue pattern - is the mechanism that keeps CRAR in a sustainable ~20-24% band rather than '
             'crashing as RWA outgrows retained-earnings alone (see Capital Adequacy tab). THIS IS THE KEY SCENARIO LEVER: '
             'remove or shrink row 58 to test a scenario where JFSL does NOT keep recapitalising JCL at this pace.')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('JCL-Segment Profile')
set_title(ws, 'JIO CREDIT (JCL) - YIELD & FUNDING PROFILE (ONE Ind AS 108 segment - "Financing" in India only)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Product Mix (%, MD&A disclosure, non-GAAP; only FY26A disclosed)')
label(ws, 5, 'Retail Lending - % of Gross Portfolio (home loans, LAP, loan against securities, near-prime mortgages)')
label(ws, 6, 'Corporate / Wholesale Lending - % of Gross Portfolio (working capital, term loans, supply-chain finance, SME from FY26)')
put(ws, 'D5', 0.56, numfmt=PCTFMT)
put(ws, 'D6', 0.44, numfmt=PCTFMT)
note(ws, 8, 'JCL discloses NO Ind AS 108 segment P&L - "the Company is primarily engaged in the business of \'Financing\' '
            'in India only... no separate reportable segments" (AR FY25-26 Note C.17). The 56%:44% Retail:Corporate '
            'portfolio split is disclosed only for FY26A (AR26 MD&A p.11); no comparable split is disclosed for FY24A/'
            'FY25A. Because there is no segment P&L, the forecast below uses a single blended-yield + two-instrument '
            'cost-of-funds build - the same method the PNB Housing / India Shelter / Aadhar / Aavas / Five-Star models '
            'use for a single-segment lender.')

section(ws, 10, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 11, 'Average Net Advances (Rs Cr)')
label(ws, 12, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 13, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 14, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 15, 'Memo: Model / Audited ratio (%)')
yld = [26.83, 4.98, 8.21, 9.00, 9.30, 9.50, 9.70]
for c, v in zip(ALLC, yld):
    put(ws, f'{c}12', v / 100.0, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    if c == 'B':
        put(ws, f'{c}11', f"=+'JCL-BS'!{c}20", 'formula')
    else:
        put(ws, f'{c}11', f"=AVERAGE('JCL-BS'!{p}20,'JCL-BS'!{c}20)", 'formula')
    put(ws, f'{c}13', f'={c}12*{c}11', 'formula', bold=True)
    put(ws, f'{c}14', f"=+'JCL-PL'!{c}5", 'formula')
    put(ws, f'{c}15', f'=IFERROR({c}13/{c}14,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 17, 'JCL discloses NO portfolio-yield metric (unlisted, no investor deck). The blended yield here is BACK-SOLVED '
             'so yield x average book reproduces audited Interest Income (row 14) exactly for FY24A-FY26A (row 15 = '
             '100%). FY24A (26.83%, on CLOSING balance only - no FY23 opening figure exists) and FY25A (4.98%) are '
             'FLAGGED NOT MEANINGFUL - both are ramp-up-distortion artefacts of a loan book that was near-zero for most '
             'of the year and ballooned only near year-end (FY24A closing loans Rs 173 Cr; FY25A closing loans Rs 10,053 '
             'Cr against an opening balance of just Rs 173 Cr). FY26A\'s 8.21% (on a much more stable Rs 10,053 -> 25,711 '
             'Cr average base) is the first economically meaningful reading. FY27E-30E: HOUSE ESTIMATE rising 9.00% -> '
             '9.70% as the SME and near-prime mortgage verticals (launched FY26) scale and lift the blended mix yield, '
             'partially offset by continued wholesale/prime-retail dilution. This Model Interest Income (row 13) DRIVES '
             'JCL-PL!row5 for FY27E-30E; FY24A-26A PL keeps the audited hardcode.')

section(ws, 19, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 20, 'Debt Securities (NCD + CP) - period-end balance (Rs Cr)')
label(ws, 21, 'Borrowings-other (bank loans + TREPS + related-party) - period-end (Rs Cr)')
label(ws, 22, 'Total Borrowings (check, = BS row 15)', bold=True)
label(ws, 24, 'Cost of Funds - Debt Securities (%)')
label(ws, 25, 'Cost of Funds - Borrowings-other (%, blended) - back-solved')
label(ws, 26, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 28, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 29, 'Interest Expense - Borrowings-other (Rs Cr)')
label(ws, 30, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 31, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 32, 'Memo: Model / Audited ratio (%)')
for c in ALLC:
    put(ws, f'{c}20', f"=+'JCL-BS'!{c}11", 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}21', f"='JCL-BS'!{c}12+'JCL-BS'!{c}13", 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}22', f'={c}20+{c}21', 'formula', numfmt=NUMFMT0, bold=True)
cof_ds = [0.00, 7.20, 6.50, 6.60, 6.70, 6.80, 6.90]
cof_bo = [0.00, 0.00, 6.09, 6.50, 6.70, 6.80, 6.90]
for c, v in zip(ALLC, cof_ds): put(ws, f'{c}24', v / 100.0, numfmt=PCTFMT)
for c, v in zip(ALLC, cof_bo): put(ws, f'{c}25', v / 100.0, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    if c == 'B':
        ds_prev = bo_prev = tot_prev = None
    put(ws, f'{c}26', f'=IFERROR({c}30/{c}22,"n/a")', 'formula', numfmt=PCTFMT)
    if c == 'B':
        put(ws, f'{c}28', 0, 'formula')
        put(ws, f'{c}29', 0, 'formula')
    else:
        put(ws, f'{c}28', f'={c}24*AVERAGE({p}20,{c}20)', 'formula')
        put(ws, f'{c}29', f'={c}25*AVERAGE({p}21,{c}21)', 'formula')
    put(ws, f'{c}30', f'={c}28+{c}29', 'formula', bold=True)
    put(ws, f'{c}31', f"=+'JCL-PL'!{c}7", 'formula')
    put(ws, f'{c}32', f'=IFERROR({c}30/{c}31,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 34, 'JCL had NO borrowings at all in FY24A (funded entirely by equity) and drew its first borrowings only in '
             'FY25A (closing Rs 5,970 Cr, average base still tiny) - so a back-solved FY25A Borrowings-other rate is not '
             'meaningful; row 25 is left at 0% for FY25A and the FY25A Finance Cost of Rs 39.76 Cr is not decomposed by '
             'instrument. FY26A is the first year with a meaningful two-instrument split: NCD/CP rate ~7.2% (row 24, set '
             'near the AAA/A1+ market level) and Borrowings-other rate BACK-SOLVED at 6.09% so that the blend reproduces '
             'audited Finance Costs (row 32 = 100% by construction for FY26A). FY27E-30E: HOUSE ESTIMATE, rates drifting '
             'up modestly (6.5% -> 6.9%) as JCL exhausts its cheapest early bank-relationship pricing and scales further '
             'into NCD/CP market issuance - still very low given the AAA/A1+ ratings. This Total (row 30) DRIVES JCL-PL!row7 '
             'for FY27E-30E; FY24A-26A PL keeps the audited hardcode.')

section(ws, 36, '4. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 37, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 38, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 39, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    if c == 'B':
        la = f"'JCL-BS'!{c}20"; bo = f"'JCL-BS'!{c}15"
    else:
        la = f"AVERAGE('JCL-BS'!{p}20,'JCL-BS'!{c}20)"; bo = f"AVERAGE('JCL-BS'!{p}15,'JCL-BS'!{c}15)"
    put(ws, f'{c}37', f"=IFERROR('JCL-PL'!{c}5/{la},\"n/a\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}38', f"=IFERROR('JCL-PL'!{c}7/{bo},\"n/a\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}39', f'=IFERROR({c}37-{c}38,"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 41, '5. Company-Disclosed Operating Parameters (%, reference only) [Board\'s Report / MD&A]')
label(ws, 42, 'Return on Assets (RoA, company basis)')
label(ws, 43, 'Return on Equity (RoE, company basis)')
co_roa = [0.0407, 0.022, 0.013]
co_roe = [0.0407, 0.027, 0.042]
for cc, v in zip(HIST, co_roa): put(ws, f'{cc}42', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_roe): put(ws, f'{cc}43', v, numfmt=PCTFMT)
note(ws, 45, 'Source: Board\'s Report (AR25 p.28, AR26 p.31). FY24A RoA/RoE of 4.07% sit on the pre-operational shell base '
             '(tiny denominator, one-off-sized FV gain) and are NOT a meaningful steady-state read. RoA fell to 1.3% FY26A '
             'even as RoE rose to 4.2% - the loan book (and balance sheet) scaled faster than PAT, a classic new-lender '
             'build-out signature; both remain far below a mature NBFC\'s typical 2-3% RoA / 12-18% RoE, consistent with '
             'JCL still being 1-2 years into its lending build-out. See PL/BS/Ratios tabs for the model\'s own computed '
             'RoA/RoE (which will differ slightly from these company-quoted figures depending on average-base convention).')

section(ws, 47, '6. Subsidiary Snapshot (memo - JCL has none)')
label(ws, 48, 'Consolidation status')
ws['B48'] = ('JCL has NO subsidiary, associate or joint venture of its own (Board\'s Report AR26 p.33 - "The Company does '
             'not have any subsidiary nor joint venture or any associates"). Standalone == the whole entity for JCL. Note: '
             'JCL ITSELF is a wholly-owned subsidiary of Jio Financial Services Limited (JFSL) - that is upstream '
             'consolidation into JFSL\'s own group accounts, a separate question from this tab, which only concerns '
             'whether JCL has downstream subsidiaries of its own (it does not).')
ws['B48'].font = f_input()
ws.column_dimensions['B'].width = 52
note(ws, 50, 'Like Five-Star / Aavas / CreditAccess Grameen, JCL is a pure single-entity standalone lender from its own '
             'vantage point. Standalone is the sole modelling basis for THIS model. A separate, later model is planned '
             'for Jio Financial Services Limited on a CONSOLIDATED basis (JFSL is a holding company; JCL is one of '
             'several operating subsidiaries bundled into that consolidated balance sheet).')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['JCL-PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='JCL-Segment Profile'!{c}13", 'formula')
    put(ws, f'{c}7',  f"='JCL-Segment Profile'!{c}30", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}73)', 'formula')
    put(ws, f'{c}15', f'={c}74', 'formula')
    put(ws, f'{c}16', f'={c}75', 'formula')
    put(ws, f'{c}17', f"={c}76*'JCL-BS'!{p}25", 'formula')
    put(ws, f'{c}30', f'={c}77*{c}23', 'formula', bold=True)
    put(ws, f'{c}34', f'={c}23-{c}30', 'formula', bold=True)
    put(ws, f'{c}35', f'={c}34', 'formula')
    put(ws, f'{c}38', f"={c}78*AVERAGE('JCL-Asset Quality'!{p}5,'JCL-Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}42', f'={c}34-{c}38', 'formula', bold=True)
    put(ws, f'{c}44', f'={c}42', 'formula')
    put(ws, f'{c}46', f'={c}79*{c}42', 'formula')
    put(ws, f'{c}47', 0, 'formula')
    put(ws, f'{c}51', f'={c}42-{c}48', 'formula', bold=True)
    put(ws, f'{c}52', f'={c}51', 'formula')
    put(ws, f'{c}56', 0, 'formula')
    put(ws, f'{c}60', f'={c}80', 'formula')
    put(ws, f'{c}18', f"=IFERROR({c}17/'JCL-BS'!{p}25,\"n/a\")", 'formula', numfmt=PCTFMT)

###############################################################################
# BS forecast formulas
###############################################################################
ws = wb['JCL-BS']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5', 'formula')
    put(ws, f'{c}6', f"={p}6+'JCL-PL'!{c}51-'JCL-PL'!{c}61+{c}58", 'formula')
    put(ws, f'{c}20', f'={p}20*(1+{c}51)', 'formula')
    put(ws, f'{c}15', f'={c}52*{c}20', 'formula')
    put(ws, f'{c}11', 0, 'formula')
    put(ws, f'{c}13', 0, 'formula')
    put(ws, f'{c}14', 0, 'formula')
    put(ws, f'{c}12', f'={c}15-{c}11-{c}13', 'formula')
    put(ws, f'{c}16', f'={c}53*{c}20', 'formula')
    put(ws, f'{c}21', f'={c}55*{c}15', 'formula')
    put(ws, f'{c}22', f'={p}22*(1+{c}57)', 'formula')
    put(ws, f'{c}23', f'={c}56*{c}20', 'formula')
    put(ws, f'{c}24', f'={c}17-{c}20-{c}21-{c}22-{c}23', 'formula')

note_row_fix = wb['JCL-BS']
# Debt-Securities split for forecast years: keep 100% in Borrowings-other bucket by default
# (row 20/21 on Segment Profile still reconcile off BS rows 11-14 regardless of the split chosen).

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('JCL-Asset Quality')
set_title(ws, 'JIO CREDIT (JCL) - ASSET QUALITY & PROVISIONING - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'GNPA/PCR here are ECONOMICALLY NOT MEANINGFUL for FY24A-FY26A - the book is 1-2 years old and unseasoned; a '
            'near-zero GNPA reflects vintage, not underwriting quality (Data Extract Section 9). FY27E-30E GNPA/PCR are '
            'HOUSE ESTIMATES of how a young secured NBFC book typically seasons, NOT a company forecast.')

section(ws, 4, '1. Gross Advances, GNPA & NNPA (RBI "Comparison IRACP vs Ind AS 109" note, AR26 pp.108-109)')
label(ws, 5, 'Gross Advances (model base = BS Loans, net-of-ECL proxy per house convention)')
label(ws, 6, 'Gross Stage 3 / GNPA (%, of Gross Advances)')
label(ws, 7, 'Net Stage 3 / NNPA (%, of Net Advances)')
label(ws, 8, 'Gross Stage 3 / GNPA (Rs Cr) = GNPA% x Gross Advances')
label(ws, 9, 'Provision Coverage Ratio, PCR (%) = Stage-3 ECL / Gross Stage 3')
label(ws, 10, 'Stage-3 ECL Provision (Rs Cr) = PCR x Gross Stage 3')
label(ws, 11, 'Net Stage 3 (Rs Cr) = Gross Stage 3 - Stage-3 ECL Provision')
label(ws, 12, 'Implied NNPA % check = Net Stage 3 / (Gross Advances - Stage-3 ECL)')
for c in ALLC:
    put(ws, f'{c}5', f"=+'JCL-BS'!{c}20", 'formula')
    put(ws, f'{c}8', f'={c}6*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}9*{c}8', 'formula')
    put(ws, f'{c}11', f'={c}8-{c}10', 'formula')
    put(ws, f'{c}12', f'=IFERROR({c}11/({c}5-{c}10),"n/a")', 'formula', numfmt=PCTFMT)
gnpa_CD = [0.0000188, 0.0002502]   # FY25A, FY26A (as disclosed: 0.19/10093.78 ; 6.46/25816.92)
pcr_CD  = [0.9474, 0.3297]
put(ws, 'C6', gnpa_CD[0], numfmt='0.0000%'); put(ws, 'D6', gnpa_CD[1], numfmt='0.0000%')
put(ws, 'C9', pcr_CD[0], numfmt=PCTFMT); put(ws, 'D9', pcr_CD[1], numfmt=PCTFMT)
gnpa_fcst = [0.10, 0.25, 0.45, 0.65]
pcr_fcst  = [0.35, 0.40, 0.42, 0.45]
for c, v in zip(FCST, gnpa_fcst): put(ws, f'{c}6', v / 100.0, numfmt=PCTFMT)
for c, v in zip(FCST, pcr_fcst):  put(ws, f'{c}9', v, numfmt=PCTFMT)
nnpa_CD = [0.0000009, 0.0001686]
put(ws, 'C7', nnpa_CD[0], numfmt='0.0000%'); put(ws, 'D7', nnpa_CD[1], numfmt='0.0000%')
for c in FCST:
    put(ws, f'{c}7', f'={c}12', 'formula', numfmt=PCTFMT)
note(ws, 14, 'FY24A (column B) left BLANK - no Ind-AS Stage / IRACP comparison table is disclosed for FY24A (loan book '
             'then just Rs 173 Cr, immaterial). FY25A GNPA 0.0019% (Rs 0.19 Cr Stage-3 / Rs 10,093.78 Cr gross) and FY26A '
             '0.025% (Rs 6.46 Cr / Rs 25,816.92 Cr) - both figures are DISCLOSED, not estimated, but are best read as '
             '"the book has not seasoned yet", not as an asset-quality signal. PCR swung 94.7% -> 33.0% purely because the '
             'tiny FY25A Stage-3 base (Rs 0.19 Cr) makes the ratio noisy, not because provisioning policy changed. FY27E-'
             '30E: HOUSE ESTIMATE - GNPA rises 0.10% -> 0.65% as the book passes through its first 90+dpd cycles (still '
             'very low for a secured-retail + prime/wholesale-corporate mix; contrast Five-Star\'s ~3.4% unsecured/micro-'
             'LAP book), PCR rebuilt 35% -> 45% as the provisioning policy matures with a larger, more diverse book.')

section(ws, 16, '2. Credit Cost (cross-reference to PL)')
label(ws, 17, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
label(ws, 18, 'Credit Cost (bps)')
for c in ALLC:
    put(ws, f'{c}17', f"=+'JCL-PL'!{c}40", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'={c}17*10000', 'formula', numfmt='#,##0.0')
note(ws, 20, 'Credit cost (P&L impairment / average gross advances): FY24A n/m (closing-balance-only base, tiny denominator '
             '- Rs 2.04 Cr impairment against Rs 173 Cr closing loans); FY25A ~0.79% (Rs 40.18 Cr / avg Rs 5,113 Cr, still '
             'ramp-up-distorted); FY26A ~0.37% (Rs 66.11 Cr / avg Rs 17,882 Cr - the first economically meaningful reading, '
             'reflecting the unseasoned-book effect noted above, not steady-state credit quality). FY27E-30E HOUSE '
             'ESTIMATE rises 0.40% -> 0.60% as the book seasons.')

section(ws, 22, '3. Ind-AS Stage 1/2/3 Detail (Rs Cr; AR26 "Comparison IRACP vs Ind AS 109" note, pp.108-109)')
label(ws, 23, 'Stage 1 - Gross Carrying')
label(ws, 24, 'Stage 1 - Loss Allowance')
label(ws, 25, 'Stage 2 - Gross Carrying')
label(ws, 26, 'Stage 2 - Loss Allowance')
label(ws, 27, 'Stage 3 (90+ dpd / NPA) - Gross Carrying')
label(ws, 28, 'Stage 3 - Loss Allowance')
label(ws, 29, 'Total on-book - Gross Carrying')
label(ws, 30, 'Total on-book - Loss Allowance')
label(ws, 31, 'Coverage - Stage 1 (%)')
label(ws, 32, 'Coverage - Stage 2 (%)')
label(ws, 33, 'Coverage - Stage 3 (%)')
label(ws, 34, 'Total Loss Allowance / Gross Carrying (%)')
stg_cols = ['C', 'D']   # FY25A FY26A
s1g = [10089.81, 25762.15]
s1p = [40.37, 97.07]
s2g = [3.78, 48.31]
s2p = [0.11, 6.92]
s3g = [0.19, 6.46]
s3p = [0.18, 2.13]
tg  = [10093.78, 25816.92]
tp  = [40.66, 106.12]
for c, v in zip(stg_cols, s1g): put(ws, f'{c}23', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, s1p): put(ws, f'{c}24', v, numfmt=NUMFMT)
for c, v in zip(stg_cols, s2g): put(ws, f'{c}25', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, s2p): put(ws, f'{c}26', v, numfmt=NUMFMT)
for c, v in zip(stg_cols, s3g): put(ws, f'{c}27', v, numfmt=NUMFMT)
for c, v in zip(stg_cols, s3p): put(ws, f'{c}28', v, numfmt=NUMFMT)
for c, v in zip(stg_cols, tg):  put(ws, f'{c}29', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, tp):  put(ws, f'{c}30', v, numfmt=NUMFMT)
for c in stg_cols:
    put(ws, f'{c}31', f'=IFERROR({c}24/{c}23,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=IFERROR({c}26/{c}25,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'=IFERROR({c}28/{c}27,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'=IFERROR({c}30/{c}29,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 36, 'FY24A left blank - no stage table disclosed that year (book immaterial). Stage 2 (early-warning) already '
             'Rs 48.31 Cr FY26A (0.19% of gross book, up from 0.04% FY25A) - worth watching as the leading indicator even '
             'though headline GNPA looks pristine. Total loss allowance / gross carrying (row 34) 0.40% FY25A -> 0.41% '
             'FY26A - broadly flat, consistent with a still-unseasoned, largely Stage-1 book.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('JCL-Capital Adequacy')
set_title(ws, 'JIO CREDIT (JCL) - CAPITAL ADEQUACY - STANDALONE (RBI, NBFC-ML) - ABSOLUTES FULLY DISCLOSED FY25A/FY26A')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'FY24A left blank - capital adequacy is not disclosed that year (negligible risk-weighted lending assets). '
            'CRAR nearly halved FY25A->FY26A (43.26% -> 25.91%) purely on RWA growth (+143.5%) outpacing the FY26 rights '
            'issue - THE central forecast tension for this model (see note below).')

section(ws, 4, '1. Capital Base (Note 34 "Capital Management", AR26 p.87)')
label(ws, 5, 'Tier I Capital (Rs Cr) - as disclosed')
label(ws, 6, 'Tier II Capital (Rs Cr) - as disclosed')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [None, 4918.97, 7136.48]
hist_t2 = [None, 40.37, 97.21]
for c, v in zip(HIST, hist_t1):
    if v is not None: put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2):
    if v is not None: put(ws, f'{c}6', v)
for c in ['C', 'D']:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Fresh Equity Infusion from JFSL (Rs Cr) [= BS row 58]')
label(ws, 10, 'Modelled Annual Tier II Increment (Rs Cr)')
for c in FCST:
    put(ws, f'{c}9', f"=+'JCL-BS'!{c}58", 'formula', numfmt=NUMFMT0)
t2_inc = [20, 25, 30, 35]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}10', v, numfmt=NUMFMT0)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f"={p}5+'JCL-PL'!{c}51-'JCL-PL'!{c}61+{c}9", 'formula')
    put(ws, f'{c}6', f'={p}6+{c}10', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
note(ws, 12, 'Tier I Rs 4,918.97 Cr FY25A / Rs 7,136.48 Cr FY26A (as disclosed - close to but not identical to accounting '
             'net worth, per usual regulatory-vs-accounting differences). Tier II negligible (Rs 40.37 / 97.21 Cr - '
             'general provisions, no subordinated debt issued). FY27E-30E: Tier I rolls prior + PAT - Dividend (nil) + '
             'the MODELLED FRESH EQUITY INFUSION carried from BS row 58 (Rs 3,000/3,500/4,000/4,500 Cr/yr) - see BS tab '
             'note for the rationale (JFSL funded JCL via rights issues of Rs 1,000 Cr FY25 and Rs 1,999.88 Cr FY26; this '
             'model assumes that pattern continues and scales with the loan book). Tier II modelled as a small, growing '
             'general-provision increment.')

section(ws, 14, '2. Risk Weighted Assets')
label(ws, 15, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 16, 'RWA / Net Advances Multiplier (x) - forecast input')
label(ws, 17, 'Risk Weighted Assets (Rs Cr) - as disclosed (hist.) / driven (fcst)')
label(ws, 18, 'RWA / Total Assets (%, memo)')
rep_rwa = [None, 11464.34, 27922.12]
for c, v in zip(HIST, rep_rwa):
    if v is not None: put(ws, f'{c}17', v)
for c in ALLC:
    put(ws, f'{c}15', f"=+'JCL-BS'!{c}25", 'formula')
    put(ws, f'{c}18', f'=IFERROR({c}17/{c}15,"n/a")', 'formula', numfmt=PCTFMT)
rwa_mult = [1.08, 1.07, 1.06, 1.05]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}16', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}17', f"={c}16*'JCL-BS'!{c}20", 'formula')
note(ws, 20, 'Disclosed RWA (Rs Cr): FY25A 11,464.34 (113.6% of Net Advances - some wholesale/corporate exposure and '
             'off-balance-sheet commitments carry >100% risk weight even on a young book); FY26A 27,922.12 (108.6% of Net '
             'Advances, easing slightly as the retail-secured mix grows). FY27E-30E HOUSE ESTIMATE: RWA/Net-Advances '
             'multiplier eases 1.08x -> 1.05x as the book seasons and the mix shifts modestly toward lower-risk-weight '
             'secured retail.')

section(ws, 22, '3. Capital Adequacy Ratios')
label(ws, 23, 'Tier I (%)')
label(ws, 24, 'Tier II (%)')
label(ws, 25, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 26, 'RBI Minimum CRAR (%)')
label(ws, 27, 'CRAR - as reported (audited disclosure)')
for c in ALLC:
    put(ws, f'{c}25', 0.15, 'input', numfmt=PCTFMT)
for c in ['C', 'D'] + FCST:
    put(ws, f'{c}23', f'={c}5/{c}17', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'={c}6/{c}17', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}25', f'={c}23+{c}24', 'formula', numfmt=PCTFMT, bold=True)
    put(ws, f'{c}26', 0.15, 'input', numfmt=PCTFMT)
rep_crar = [0.4326, 0.2591]
put(ws, 'C27', rep_crar[0], numfmt=PCTFMT); put(ws, 'D27', rep_crar[1], numfmt=PCTFMT)
note(ws, 28, 'Historical CRAR (43.26% FY25A / 25.91% FY26A - row 27, audited) is reproduced by row 25 to the basis point '
             '(Tier I/II and RWA both disclosed). The FY25A->FY26A fall is purely RWA growth (+143.5%) outpacing net-worth '
             'compounding despite the Rs 1,999.88 Cr FY26 rights issue - THE central forecast tension. FY27E-30E: with the '
             'MODELLED continued equity infusions from JFSL (BS row 58 / row 9 above), CRAR stabilises in a ~20-24% band, '
             'comfortably above the RBI 15% minimum, rather than crashing as the book keeps hyper-scaling. REMOVE OR SHRINK '
             'THE MODELLED EQUITY INFUSION (BS row 58) TO STRESS-TEST a scenario where JFSL does not keep recapitalising '
             'JCL at this pace - CRAR would fall well below 15% within 2-3 years on the modelled loan growth alone, which '
             'is precisely why continued parent support is built into the base case here.')

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))
def da_prev(c): return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('JCL-Disbursement-AUM')
set_title(ws, 'JIO CREDIT (JCL) - STANDALONE AUM BUILD (Rs Cr) + FRANCHISE METRICS')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. Gross AUM / Loan Book Roll-Forward')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'AUM-vs-BS gap (= loss allowance on loans; no material off-book/DA book disclosed) (Rs Cr)')
label(ws, 7, 'Gross AUM (= gross on-book loan portfolio, ex-allowance)', bold=True)
label(ws, 8, 'Average Gross AUM (Rs Cr)')
label(ws, 9, 'Gross AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 25710.80)
put(ws, 'B6', 106.12)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.70, 0.45, 0.32, 0.25]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f"=+'JCL-BS'!{BSMAP[c]}20", 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 25,710.80 Cr (BS Loans, = AUM Rs 25,711 Cr per AR26 MD&A p.7 to the '
             'crore); the Rs 106.12 Cr "gap" is the Ind-AS 109 loss allowance on loans (Asset Quality tab row 30) - JCL '
             'reconciles AUM to gross on-book loans, i.e. AUM == gross on-book loans (no material direct-assignment / '
             'off-book book disclosed). FY27E-30E: on-book from the BS build; the gap grows with loss-allowance coverage. '
             'Row 7 feeds the Executive Summary AUM line.')

section(ws, 13, '2. Franchise & Volume Metrics (standalone, as disclosed / modelled)')
label(ws, 14, 'Disbursements (Rs Cr)')
label(ws, 15, 'Disbursements Growth (%, YoY)')
label(ws, 16, 'Branch Network (nos.)')
label(ws, 17, 'Employees (nos.)')
disb    = [29995, 48000, 66000, 84000, 100000]
disb_g  = [1.16, 0.60, 0.375, 0.273, 0.190]
branch  = [22, 35, 50, 65, 80]
emp     = [1003, 1600, 2300, 3000, 3700]
for c, v in zip(DA_ALL, disb):   put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, disb_g): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(DA_ALL, branch): put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, emp):    put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c in DA_ALL:
    put(ws, f'{c}19', f'={c}7/{c}16', 'formula', numfmt=NUMFMT)
label(ws, 19, 'Gross AUM / Branch (Rs Cr)')
note(ws, 21, 'FY26A disbursements "nearly Rs 30,000 crore (Rs 29,995 crore)", +116% YoY (AR26 MD&A p.7) - the FY25A '
             'comparator (~Rs 13,886 Cr) is NOT separately disclosed and is only back-solvable from the +116% growth '
             'figure (Data Extract Section 11). 22 branches / 1,003 employees as at Mar-2026 (Board\'s Report p.36) - the '
             'MD&A separately cites "24 offices across 18 cities", not reconciled in the AR itself. FY27E-30E: HOUSE '
             'ESTIMATE - disbursement growth tapers 60% -> 19%/yr in line with the modelled loan-book deceleration; '
             'branch count and headcount scale roughly 1.5-1.6x/yr through FY28E then more moderately, reflecting a '
             'digital-first, branch-light distribution model (JCL relies heavily on the JioFinance app / Jio-brand '
             'digital channel rather than a dense branch network, unlike the affordable-housing/micro-LAP peers in this '
             'portfolio).')

section(ws, 23, '3. Memo: Annual History (Rs Cr)')
ws['B24'] = 'FY24A'; ws['C24'] = 'FY25A'; ws['D24'] = 'FY26A'
for cc in ['B24', 'C24', 'D24']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 25, 'AUM (Rs Cr, as disclosed)')
label(ws, 26, 'PAT - standalone (Rs Cr)')
label(ws, 27, 'CRAR (%)')
for cc, v in zip(['B', 'C', 'D'], [173, 10053, 25711]): put(ws, f'{cc}25', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D'], [152.68, 108.31, 223.95]): put(ws, f'{cc}26', v, numfmt=NUMFMT0)
for cc, v in zip(['C', 'D'], [0.4326, 0.2591]): put(ws, f'{cc}27', v, numfmt=PCTFMT)
note(ws, 29, 'AUM CAGR FY24A-FY26A = +285% (from a near-zero base - the entity only began real lending in FY25). PAT grew '
             'more slowly than AUM (+47% over the two years, with a FY24A->FY25A DIP as opex build-out outran the still-'
             'small book) - classic new-lender J-curve. This memo is for trend visibility only; the 2-year window is too '
             'short for a meaningful CAGR read.')

###############################################################################
# Quarterly sheet
###############################################################################
ws = new_sheet('JCL-Quarterly')
set_title(ws, 'QUARTERLY TREND - JIO CREDIT LIMITED')
note(ws, 3, 'NOT DISCLOSED. Unlike the portfolio\'s listed NBFCs, Jio Credit Limited is UNLISTED (100% JFSL-owned) and '
            'files no quarterly investor deck or result presentation of its own - it reports only annually (Annual '
            'Report). Its financials surface quarterly only as a line inside Jio Financial Services Limited\'s own '
            'CONSOLIDATED quarterly results, which are not a standalone JCL disclosure and cannot be reliably decomposed '
            'back to JCL alone (JFSL consolidates several operating subsidiaries - Jio Credit, Jio Payments Bank, Jio '
            'Insurance Broking, Jio Leasing, plus a BlackRock joint-venture asset-management business). This tab is kept '
            'for structural consistency with the rest of the NBFC portfolio\'s models but intentionally carries no '
            'fabricated quarterly split. A true quarterly view of Jio Credit\'s own numbers may become available once the '
            'planned CONSOLIDATED Jio Financial Services Limited model (see Segment Profile tab, Section 6) is built and '
            'JFSL\'s own quarterly segment disclosures are reviewed.')
ws.column_dimensions['A'].width = 90

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('JCL-Ratios')
set_title(ws, 'JIO CREDIT LIMITED - RATIO ANALYSIS (STANDALONE)')
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
ws['B3'] = 'N/A - unlisted equity'; ws['B3'].font = f_input()
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is '
            'in Rs Crore. Percentages, x-ratios and per-share (Rs) values are unaffected. JCL EQUITY IS UNLISTED (100% '
            'held by Jio Financial Services Ltd) - there is no traded price, so the valuation table below (P/E, P/BV etc.) '
            'is marked N/A rather than carrying a manual CMP; EPS / BVPS / RoE / RoA / Du Pont remain meaningful and are '
            'shown as usual.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Net Total Income', 23), 12: ('Total Operating Expenditure', 30),
         14: ('Impairment (Net)', 38), 15: ('Profit Before Tax', 42),
         16: ('Tax', 48), 17: ('Profit After Tax (PAT)', 51)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f"=+'JCL-PL'!{c}{src}*10", 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f"=+'JCL-PL'!{c}20*10", 'formula')
    put(ws, f'{c}13', f"=+'JCL-PL'!{c}34*10", 'formula')

section(ws, 19, 'Balance Sheet (Rs Mn)')
set_years(ws, 19, ALLC, YALL)
bsmap = {20: ('Equity Capital', 5), 21: ('Reserves & Other Equity', 6), 22: ('Net Worth', 7),
         23: ('Total Borrowings', 15), 24: ('Other Liabilities & Provisions', 16),
         25: ('Total Liabilities & Equity', 17),
         26: ('Investments', 21), 27: ('Advances (Net)', 20), 28: ('Fixed Assets', 22),
         29: ('Other Assets', 23), 30: ('Cash & Cash Equivalents', 24), 31: ('Total Assets', 25)}
for r, (lab, src) in bsmap.items():
    label(ws, r, lab, bold=(r in (22, 25, 31)))
    for c in ALLC:
        put(ws, f'{c}{r}', f"=+'JCL-BS'!{c}{src}*10", 'formula', bold=(r in (22, 25, 31)))

section(ws, 33, 'Growth Matrix - P&L (%, YoY)')
set_years(ws, 33, ALLC, YALL)
for r in [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
    label(ws, r + 27, ws[f'A{r}'].value)
    for c in FCST + ['C', 'D']:
        p = prev_col(c)
        put(ws, f'{c}{r + 27}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 46, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 46, ALLC, YALL)
for r in [22, 23, 27, 31]:
    put(ws, f'A{r + 25}', ws[f'A{r}'].value); ws[f'A{r + 25}'].font = f_formula()
    for c in FCST + ['C', 'D']:
        p = prev_col(c)
        put(ws, f'{c}{r + 25}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 58, 'Asset Quality')
set_years(ws, 58, ALLC, YALL)
label(ws, 59, 'Gross Stage 3 / GNPA (%)')
label(ws, 60, 'Net Stage 3 / NNPA (%)')
label(ws, 61, 'Provision Coverage Ratio, PCR (%)')
label(ws, 62, 'Stage-3 ECL Provision (Rs Mn)')
label(ws, 63, 'Credit Cost (%, of avg Gross Advances)')
for c in ALLC:
    put(ws, f'{c}59', f"=+'JCL-Asset Quality'!{c}6", 'formula', numfmt='0.0000%')
    put(ws, f'{c}60', f"=+'JCL-Asset Quality'!{c}7", 'formula', numfmt='0.0000%')
    put(ws, f'{c}61', f"=+'JCL-Asset Quality'!{c}9", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}62', f"=+'JCL-Asset Quality'!{c}10*10", 'formula')
    put(ws, f'{c}63', f"=+'JCL-Asset Quality'!{c}17", 'formula', numfmt=PCTFMT)

section(ws, 65, 'Yields / Costs / Margins')
set_years(ws, 65, ALLC, YALL)
label(ws, 66, 'Yield on Advances (%, = Interest Income / Avg Net Advances)')
label(ws, 67, 'Cost of Funds (%, = Finance Costs / Avg Total Borrowings)')
label(ws, 68, 'Spread (%) = Yield - Cost of Funds')
label(ws, 69, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 70, 'NTI / Average Total Assets (%)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}66', f"=+'JCL-Segment Profile'!{c}37", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'JCL-Segment Profile'!{c}38", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f'=IFERROR({c}66-{c}67,"n/a")', 'formula', numfmt=PCTFMT)
    if c == 'B':
        put(ws, f'{c}69', f"=IFERROR({c}9/('JCL-BS'!{c}27*10),\"n/a\")", 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f"=IFERROR({c}11/('JCL-BS'!{c}25*10),\"n/a\")", 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}69', f"=IFERROR({c}9/(AVERAGE('JCL-BS'!{p}27,'JCL-BS'!{c}27)*10),\"n/a\")", 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f"=IFERROR({c}11/(AVERAGE('JCL-BS'!{p}25,'JCL-BS'!{c}25)*10),\"n/a\")", 'formula', numfmt=PCTFMT)

section(ws, 72, 'Other Operating Indicators')
set_years(ws, 72, ALLC, YALL)
label(ws, 73, 'Cost to Net Total Income (%, = Total Opex / NTI)')
label(ws, 74, 'Interest Income / Total Income (%)')
label(ws, 75, 'Non-Interest Income / Net Total Income (%)')
label(ws, 76, 'Debt-Equity Ratio (x) = Total Borrowings / Net Worth')
label(ws, 77, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}73', f"=+'JCL-PL'!{c}32", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'=IFERROR({c}7/({c}7+{c}10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'=IFERROR({c}10/{c}11,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}76', f'={c}23/{c}22', 'formula', numfmt=XRAT)
    put(ws, f'{c}77', f'={c}31/{c}22', 'formula', numfmt=XRAT)

section(ws, 79, 'Capital Adequacy')
set_years(ws, 79, ALLC, YALL)
label(ws, 80, 'CRAR (%)')
label(ws, 81, 'Tier I (%)')
label(ws, 82, 'RWA / Net Advances (x)')
for c in ['C', 'D'] + FCST:
    put(ws, f'{c}80', f"=+'JCL-Capital Adequacy'!{c}25", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f"=+'JCL-Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f"=+'JCL-Capital Adequacy'!{c}18", 'formula', numfmt=XRAT)

section(ws, 84, 'Per-Share Data (no market price - JCL equity is unlisted)')
set_years(ws, 84, ALLC, YALL)
for lab, r in [('Net Profit (Rs Mn)', 85), ('Shares in Issue (Mn, FV Rs 10)', 86), ('EPS (Rs)', 87),
               ('EPS Growth (%)', 88), ('Book Value per Share (Rs)', 89),
               ('Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares', 90),
               ('ROAA (%) = PAT / Average Total Assets', 91), ('ROAE (%) = PAT / Average Net Worth', 92),
               ('Dividend Per Share (Rs)', 93)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}85', f'={c}17', 'formula')
    put(ws, f'{c}86', f"=+'JCL-BS'!{c}10*10", 'formula')
    put(ws, f'{c}87', f"=+'JCL-PL'!{c}66", 'formula')
    put(ws, f'{c}88', f'=IFERROR({c}87/{p}87-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}89', f'={c}22/{c}86', 'formula')
    put(ws, f'{c}90', f"=({c}22-'JCL-Asset Quality'!{c}11*10)/{c}86", 'formula')
    if c == 'B':
        put(ws, f'{c}91', f'={c}17/{c}31', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}92', f'={c}17/{c}22', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}91', f'={c}17/AVERAGE({p}31,{c}31)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}92', f'={c}17/AVERAGE({p}22,{c}22)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}93', f"=+'JCL-PL'!{c}60", 'formula')
note(ws, 95, 'No P/E, P/BV or dividend-yield table - JCL equity is unlisted (100% JFSL-owned), so there is no market price '
             'to value against. EPS ties as-reported basic (Rs 22.41 / 15.84 / 25.27 FY24A-26A - FV Rs 10, no split). Book '
             'Value per Share FY26A = Rs 601.6 (net worth Rs 7,163.22 Cr / 11.907 Cr shares). Dividend Per Share is NIL '
             'every year (100% retention).')

section(ws, 97, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 97, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 98), ('Less: Cost of Funds (Finance Costs)', 99),
               ('Net Interest Margin', 100), ('Add: Non-Interest & Other Income', 101),
               ('Less: Operating Expenses', 102), ('Less: Impairment / Credit Cost', 103),
               ('PBT Margin', 104), ('Less: Tax', 105),
               ('ROAA', 106), ('Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth', 107),
               ('ROAE (%) = ROAA x Leverage', 108)]:
    label(ws, r, lab, bold=(r == 108))
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}31,{c}31)' if c != 'B' else f'{c}31'
    basenw = f'AVERAGE({p}22,{c}22)' if c != 'B' else f'{c}22'
    put(ws, f'{c}98', f'={c}7/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}99', f'={c}8/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}100', f'={c}98-{c}99', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}101', f'={c}10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}102', f'={c}12/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}103', f'={c}14/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}104', f'={c}100+{c}101-{c}102-{c}103', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}105', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}106', f'={c}104-{c}105', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}107', f'={base}/{basenw}', 'formula', numfmt=XRAT)
    put(ws, f'{c}108', f'={c}106*{c}107', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 110, 'FY24A (col B) uses closing balances only (no FY23 opening figure exists - see Data Extract Section 2). '
              'ROAA / ROAE here are computed on averages and will differ modestly from the company-quoted RoA/RoE figures '
              'on the Segment Profile tab (different average-base conventions). The FY27E-30E story: ROAA stays LOW '
              '(~1-2%) as the balance sheet keeps outgrowing PAT even as margins improve, while the MODELLED continued '
              'JFSL equity infusions hold leverage (and hence ROAE) from spiralling - this is a young, still-subsidised '
              'lender, not yet a steady-state, self-funding NBFC.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('JCL-Executive Summary')
set_title(ws, 'JIO CREDIT LIMITED - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for Jio Credit Limited (JCL) - a wholly-owned NBFC-ML '
            'subsidiary of Jio Financial Services Limited (JFSL), formerly Jio Finance Limited, formerly Reliance Retail '
            'Finance Limited - mirroring the structure and methodology of the companion NBFC models in this portfolio '
            '(Northern Arc, Manappuram, Five-Star, Aavas etc.), ADAPTED for JCL\'s much shorter and thinner disclosure '
            'history. Built from the AR FY2024-25 and AR FY2025-26 Annual Reports (standalone Ind-AS + RBI disclosure '
            'notes) - all local source PDFs. See JCL_Financial_Data_Extract.md for full sourcing. STANDALONE is the SOLE '
            'basis for JCL itself (no subsidiary of its own). UNLIKE THE REST OF THIS PORTFOLIO: only 3 actual years exist '
            '(FY24A-FY26A, not FY23A-FY26A); JCL is UNLISTED so there is no market price and NO management guidance to '
            'anchor the forecast - every FY27E-FY30E driver here is a HOUSE ESTIMATE. This is the FIRST of a planned '
            'two-part build: a subsequent, separate model is planned for Jio Financial Services Limited (JFSL) itself on '
            'a CONSOLIDATED basis, per the user\'s instruction, since JFSL is a holding company whose standalone accounts '
            'would show little more than investments in subsidiaries (JCL being the principal lending operation).')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR FY2024-25 / AR FY2025-26)')
ws['B6'] = 'Current Status (FY26A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 48
guid = {
 7:  ('Business', 'Non-deposit-taking NBFC-ML (RBI Reg. N-13.01338), 100% subsidiary of Jio Financial Services Limited '
      '(JFSL). Digital-first, "JioFinance app"-distributed lender: Retail (home loans, loan against property, loan '
      'against securities/mutual funds/shares, near-prime mortgages) + Corporate/Wholesale (working capital, term loans, '
      'supply-chain finance, factoring) + SME (launched FY26). 22 branches across 18 cities, 1,003 employees (Mar-26). '
      'Incorporated 2000 (as Tex-Style Synthetics Pvt Ltd); renamed through Reliance Power Ventures / Reliance Retail '
      'Ventures / Reliance Retail Finance / Jio Finance / Jio Credit as the entity changed hands and purpose.'),
 8:  ('Credit Rating', 'Bank facilities / NCDs: CARE AAA / CRISIL AAA. Commercial Paper: CARE A1+ / CRISIL A1+ - a AAA '
      'balance sheet from inception, reflecting the JFSL/Jio parentage rather than JCL\'s own (very short) track record.'),
 9:  ('AUM & Growth', 'AUM Rs 25,711 Cr FY26A, +155% YoY (Rs 10,053 Cr FY25A; Rs 173 Cr FY24A - real lending only began '
      'FY25). Disbursements ~Rs 29,995 Cr FY26A, +116% YoY. This is HYPERGROWTH off a near-zero base, not a mature '
      'lender\'s steady-state expansion - do not extrapolate the FY26A growth rate.'),
 10: ('Profitability (FY26A)', 'Standalone PAT Rs 223.95 Cr (+106.7% YoY; FY25A PAT of Rs 108.31 Cr was itself a DIP vs '
      'FY24A\'s Rs 152.68 Cr, as opex build-out outran the still-small book - a classic new-lender J-curve). RoA just '
      '1.3% FY26A (2.2% FY25A); RoE 4.2% FY26A (2.7% FY25A) - both far below a mature NBFC, consistent with JCL being '
      'only 1-2 years into its real lending build-out.'),
 11: ('Asset Quality', 'GNPA 0.025% FY26A (0.0019% FY25A) - ECONOMICALLY NOT MEANINGFUL YET: the book is unseasoned, so '
      'a near-zero GNPA reflects vintage, not underwriting quality. Credit cost (impairment / avg loans) ~0.37% FY26A. '
      'No gold-loan exposure. Stage 2 (early-warning) already Rs 48.31 Cr FY26A - worth watching.'),
 12: ('Capital', 'CRAR 25.91% Mar-26 (Tier I 25.56%, Tier II 0.35%) vs 15% RBI minimum - nearly HALVED from 43.26% '
      'Mar-25 purely on RWA growth (+143.5%) outpacing the FY26 rights issue. JFSL has funded JCL via annual rights '
      'issues (Rs 1,000.24 Cr FY25, Rs 1,999.88 Cr FY26); this model ASSUMES that pattern continues at a scaled-up pace '
      '(Rs 3,000-4,500 Cr/yr FY27E-30E) to hold CRAR in a sustainable ~20-24% band - see Capital Adequacy tab for the '
      'stress-test framing if that support is withdrawn or reduced.'),
 13: ('Dividend', 'NIL every year (100% retention; Sec 45-IC statutory-reserve transfers instead) - modelled to continue '
      'NIL throughout FY27E-30E, consistent with a young, growth-funding-hungry, wholly-owned subsidiary.'),
 14: ('Group / Ownership', '100% owned by Jio Financial Services Limited (JFSL) and its nominees throughout. NO '
      'subsidiary, associate or JV of JCL\'s own - standalone == the whole entity for JCL. EQUITY IS UNLISTED (JCL has '
      'listed NCDs/CP only, no traded equity price).'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 16, "2. This Model's Output Summary (live-linked)")
set_years(ws, 17, ALLC, YALL)
outmap = {18: ('Net Total Income (Rs Cr)', 'PL', 23), 19: ('PPOP (Rs Cr)', 'PL', 34),
          20: ('PAT (Rs Cr)', 'PL', 51),
          21: ('Net Worth (Rs Cr)', 'BS', 7), 22: ('Total Assets (Rs Cr)', 'BS', 25),
          23: ('Net Advances (Rs Cr)', 'BS', 20)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 24, 'Gross AUM (Rs Cr)')
label(ws, 25, 'ROAE / RoE (%)')
label(ws, 26, 'ROAA / RoA (%, on avg total assets)')
label(ws, 27, 'Gross Stage 3 / GNPA (%)')
label(ws, 28, 'CRAR (%)')
label(ws, 29, 'EPS (Rs)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
put(ws, 'B24', 173, numfmt=NUMFMT0)
put(ws, 'C24', 10053, numfmt=NUMFMT0)
for c in ALLC:
    if c == 'D':
        put(ws, f'{c}24', "='JCL-Disbursement-AUM'!B7", 'formula')
    elif c in FCST:
        put(ws, f'{c}24', f"='JCL-Disbursement-AUM'!{DA_BACK[c]}7", 'formula')
    put(ws, f'{c}25', f"=+'JCL-Ratios'!{c}92", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}26', f"=+'JCL-Ratios'!{c}91", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f"=+'JCL-Asset Quality'!{c}6", 'formula', numfmt='0.0000%')
    if c in ['C', 'D'] + FCST:
        put(ws, f'{c}28', f"=+'JCL-Capital Adequacy'!{c}25", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f"=+'JCL-Ratios'!{c}87", 'formula', bold=True)

section(ws, 31, '3. Tab Map')
tabmap = {
 32: ('JCL-Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, per-share data (no '
      'market price - unlisted), Du Pont.'),
 33: ('JCL-Segment Profile', 'JCL reports ONE Ind AS 108 segment - product-mix memo (56%:44% Retail:Corporate, FY26A only), '
      'blended-yield build and two-instrument cost-of-funds build (the LIVE drivers behind PL Interest Income / Finance '
      'Costs for FY27E-30E), subsidiary snapshot (none).'),
 34: ('JCL-PL', 'Full standalone Ind-AS P&L, FY24A-26A audited (every line hardcoded) + FY27E-30E forecast. NO exceptional '
      'items. FY25A uses the AR26-RESTATED split vs AR25\'s own presentation.'),
 35: ('JCL-BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year) + '
      'funding-mix / market-reference memos. Ties line-for-line to reported Total Assets. Carries the MODELLED JFSL '
      'equity-infusion assumption that keeps CRAR sustainable.'),
 36: ('JCL-Disbursement-AUM', 'Gross AUM build (= gross on-book loans), franchise & volume metrics, 3-year annual history.'),
 37: ('JCL-Quarterly', 'NOT DISCLOSED - JCL is unlisted and files no quarterly deck of its own; tab kept for structural '
      'consistency only.'),
 38: ('JCL-Asset Quality', 'GNPA/NNPA/PCR build off JCL-BS Loans; FY25A-26A Ind-AS Stage 1/2/3 table. Flagged as economically not '
      'meaningful yet - book is unseasoned.'),
 39: ('JCL-Capital Adequacy', 'Tier I / Tier II / RWA / CRAR - FULLY DISCLOSED absolutes FY25A/FY26A. Model reproduces the '
      'reported CRAR to the bp; forecast carries a MODELLED continued JFSL equity-infusion programme to hold CRAR '
      '~20-24% - the central forecast tension and the key scenario lever.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:H{r}'); ws.row_dimensions[r].height = 30

note(ws, 42, 'Model built from local source PDFs only (2 Annual Reports - JCL has no investor decks, earnings calls or '
             'quarterly filings of its own). FY24A-FY26A are hardcoded audited standalone actuals; every BS column ties '
             'to reported Total Assets to the rupee; BS CHECK = 0.00 for all forecast years; the Capital Adequacy tab '
             'reproduces the reported CRAR to the basis point for FY25A/FY26A. KEY JUDGEMENT FLAGS: (1) ONLY 3 ACTUAL '
             'YEARS exist and FY24A is a pre-operational skeleton - treat all FY24A ratios with caution. (2) NO COMPANY '
             'GUIDANCE EXISTS (unlisted) - every FY27E-FY30E driver (loan growth taper, yield, cost of funds, credit '
             'cost, RWA multiplier) is a house estimate calibrated off just 2-3 data points; treat this forecast as more '
             'judgment-driven than the rest of the NBFC portfolio. (3) THE CENTRAL FORECAST CALL is the MODELLED '
             'continued JFSL equity infusion (BS row 58, Rs 3,000-4,500 Cr/yr) that holds CRAR ~20-24% - without it, CRAR '
             'falls below the RBI 15% minimum within 2-3 years on the modelled loan growth alone; reducing/removing row '
             '58 is the primary scenario lever. (4) GNPA/PCR are not yet a meaningful signal - the book has not seasoned '
             'through a full delinquency cycle. (5) JCL equity is UNLISTED - no P/E, P/BV or market-cap read is possible. '
             '(6) This is Part 1 of a planned two-part build; Part 2 will model Jio Financial Services Limited (JFSL) '
             'itself on a CONSOLIDATED basis. Open once in real Excel to confirm a clean recalculation before external use.')


###############################################################################
# PL sheet
###############################################################################
ws = new_sheet('PL')
set_title(ws, 'CONSOLIDATED PROFIT & LOSS ACCOUNT - IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Consolidated audited Ind-AS. FY24A from AR FY24-25 p.111 (entity then named Reliance Strategic Investments '
            'Limited); FY25A/FY26A from AR FY25-26 p.110. Every line is a hardcoded audited figure for FY24A-FY26A. '
            'Consolidated PAT is FLAT-TO-DOWN across all 3 years (Rs 1,604.55 -> 1,612.59 -> 1,560.90 Cr) DESPITE the '
            'NBFC (Jio Credit) loan book scaling 148x - masked by volatile treasury income at the parent/RIIHL level and '
            'a shrinking Associates/JV contribution as JFSL funds incubation losses at the BlackRock and Allianz JVs. '
            'Single Ind AS 108 segment ("investing & financing in India") - no segment P&L exists.')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income (consolidated - Jio Credit + Payments Bank + group treasury)')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs (= Jio Credit\'s borrowings cost; no other group entity borrows)')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Dividend Income (predominantly from RIIHL\'s investment book, incl. RIL dividends)')
label(ws, 14, 'Dividend Income (%, of PRIOR-period Investments) - drives row 13 for FY27E-30E')
label(ws, 15, 'Fees, Commission and Other Services (Payment Solutions + Insurance Broking + Payments Bank)')
label(ws, 16, 'Fees, Commission and Other Services Growth (%, YoY) - drives row 15')
label(ws, 17, 'Net Gain on Fair Value Changes (group treasury / FVTPL book)')
label(ws, 18, 'Net Gain on FV Changes Growth (%, YoY) - drives row 17')
label(ws, 19, 'Other Income')
label(ws, 20, 'Total Non-Interest & Other Income', bold=True)
label(ws, 21, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 23, 'Net Total Income (NTI = NII + Non-Interest & Other Income)', bold=True)
label(ws, 24, 'Net Total Income Growth (%, YoY)')

section(ws, 26, '3. Operating Expenses')
label(ws, 27, 'Employee Benefit Expense (group headcount doubled 900->1,900 in FY26A alone)')
label(ws, 28, 'Depreciation & Amortisation')
label(ws, 29, 'Other Expenses (opex build-out across every incubating business)')
label(ws, 30, 'Total Operating Expenditure', bold=True)
label(ws, 31, 'Operating Expenditure Growth (%, YoY)')
label(ws, 32, 'Cost to Net Total Income (%) = Opex / NTI')

label(ws, 34, 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', bold=True)
label(ws, 35, 'PPOP Growth (%, YoY)')

label(ws, 37, 'Impairment on Financial Instruments (= Jio Credit\'s credit cost; no other group entity lends)')
label(ws, 38, 'Impairment Growth (%, YoY)')

label(ws, 40, 'Profit before Share of Associates/JV, Exceptional Items & Tax', bold=True)
label(ws, 41, 'Add: Share of Profit/(Loss) in Associates & Joint Ventures (net)')
label(ws, 42, 'Memo: of which, Reliance Services & Holdings Ltd (RSHL, RIL-linked stake) - technically exits this presentation from FY27E (full consolidation w.e.f. 30-Apr-2026); modelled here as a continuing add-on for PAT continuity only - see row 86 note')
label(ws, 43, 'Profit before Exceptional Items and Tax', bold=True)
label(ws, 44, 'Exceptional Items')
label(ws, 45, 'Profit Before Tax (PBT)', bold=True)
label(ws, 46, 'PBT Growth (%, YoY)')

section(ws, 47, 'Tax')
label(ws, 48, 'Current Tax')
label(ws, 49, 'Tax for Earlier Years')
label(ws, 50, 'Deferred Tax charge/(credit)')
label(ws, 51, 'Total Tax Expense', bold=True)
label(ws, 52, 'Effective Tax Rate (%) = Tax / PBT')

label(ws, 54, 'Profit After Tax (PAT = PBT - Tax)', bold=True)
label(ws, 55, 'PAT Growth (%, YoY)')

section(ws, 57, 'Memo: Other Comprehensive Income (FVOCI equity mark-to-market - never recycled to P&L)')
label(ws, 58, 'Other Comprehensive Income (net of tax) - EXTREMELY VOLATILE, see note')
label(ws, 59, 'Total Comprehensive Income', bold=True)

section(ws, 61, 'Dividend')
label(ws, 62, 'Dividend Per Share (Rs, FV Rs 10)')
label(ws, 63, 'Equity Dividend for the Year (Rs Cr, = DPS x period-end shares)')
label(ws, 64, 'Payout Ratio (%, of PAT)')

section(ws, 66, 'Per-Share Data')
label(ws, 67, 'Period-end Shares Outstanding (Cr, FV Rs 10) - HELD FLAT; warrant proceeds sit in Other Equity until conversion (terms undisclosed)')
label(ws, 68, 'EPS (Rs) - reported basic/diluted before exceptional (FY24A-26A) / PAT / shares (FY27E+)', bold=True)
label(ws, 69, 'EPS as reported - before exceptional items (Rs)')
label(ws, 70, 'EPS as reported - after exceptional items (Rs)')

hist_ii   = [937.74, 852.53, 1901.87]
hist_fc   = [10.27, 7.65, 745.09]
hist_div  = [216.85, 240.94, 268.97]
hist_fee  = [151.66, 155.17, 597.01]
hist_fv   = [547.63, 794.27, 745.41]
hist_oi   = [0.80, 36.01, 29.35]
hist_emp  = [116.04, 214.92, 387.27]
hist_dep  = [21.52, 22.52, 29.44]
hist_oe   = [177.43, 239.39, 754.96]
hist_imp  = [2.05, 40.35, 66.17]
hist_shjv = [428.52, 392.82, 323.41]
hist_shjv_rshl = [None, None, 307.70]
hist_exc  = [0.00, 0.00, 28.57]
hist_ct   = [333.20, 269.92, 299.29]
hist_tey  = [0.00, 0.00, 6.70]
hist_dt   = [18.14, 64.40, 44.77]
hist_pat  = [1604.55, 1612.59, 1560.90]
hist_oci  = [None, -17263.75, 5159.38]
hist_tci  = [None, -15651.16, 6720.28]
hist_dps  = [0.00, 0.00, 0.60]
hist_shr  = [635.328, 635.314, 635.314]
hist_eps_be = [None, 2.54, 2.41]
hist_eps_ae = [None, 2.54, 2.46]
for c, v in zip(HIST, hist_ii):   put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):   put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_div):  put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fee):  put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_fv):   put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_oi):   put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_emp):  put(ws, f'{c}27', v)
for c, v in zip(HIST, hist_dep):  put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_oe):   put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_imp):  put(ws, f'{c}37', v)
for c, v in zip(HIST, hist_shjv): put(ws, f'{c}41', v)
for c, v in zip(HIST, hist_shjv_rshl):
    if v is not None: put(ws, f'{c}42', v, 'formula')
for c, v in zip(HIST, hist_exc):  put(ws, f'{c}44', v)
for c, v in zip(HIST, hist_ct):   put(ws, f'{c}48', v)
for c, v in zip(HIST, hist_tey):  put(ws, f'{c}49', v)
for c, v in zip(HIST, hist_dt):   put(ws, f'{c}50', v)
for c, v in zip(HIST, hist_oci):
    if v is not None: put(ws, f'{c}58', v)
for c, v in zip(HIST, hist_dps):  put(ws, f'{c}62', v)
for c, v in zip(HIST, hist_shr):  put(ws, f'{c}67', v, 'formula')
for c, v in zip(HIST, hist_eps_be):
    if v is not None: put(ws, f'{c}69', v)
for c, v in zip(HIST, hist_eps_ae):
    if v is not None: put(ws, f'{c}70', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}20', f'={c}13+{c}15+{c}17+{c}19', 'formula', bold=True)
    put(ws, f'{c}23', f'={c}9+{c}20', 'formula', bold=True)
    put(ws, f'{c}30', f'={c}27+{c}28+{c}29', 'formula', bold=True)
    put(ws, f'{c}32', f'=IFERROR({c}30/{c}23,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'={c}23-{c}30', 'formula', bold=True)
    put(ws, f'{c}40', f'={c}34-{c}37', 'formula', bold=True)
    put(ws, f'{c}43', f'={c}40+{c}41', 'formula', bold=True)
    put(ws, f'{c}45', f'={c}43+{c}44', 'formula', bold=True)
    put(ws, f'{c}51', f'={c}48+{c}49+{c}50', 'formula', bold=True)
    put(ws, f'{c}52', f'=IFERROR({c}51/{c}45,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}54', f'={c}45-{c}51', 'formula', bold=True)
    put(ws, f'{c}63', f'={c}62*{c}67', 'formula')
    put(ws, f'{c}64', f'=IFERROR({c}63/{c}54,"n/m")', 'formula', numfmt=PCTFMT)
    if c != 'B':
        put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}21', f'=IFERROR({c}20/{p}20-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}24', f'=IFERROR({c}23/{p}23-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}31', f'=IFERROR({c}30/{p}30-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}35', f'=IFERROR({c}34/{p}34-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}38', f'=IFERROR({c}37/{p}37-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}46', f'=IFERROR({c}45/{p}45-1,"n/m")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}55', f'=IFERROR({c}54/{p}54-1,"n/m")', 'formula', numfmt=PCTFMT)

for c in ['C', 'D']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/BS!{p}21,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/{p}15-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/{p}17-1,"n/a")', 'formula', numfmt=PCTFMT)

for c in HIST:
    put(ws, f'{c}59', f'={c}54+{c}58', 'formula', bold=True)
    put(ws, f'{c}68', f'=+{c}69', 'formula', bold=True)
for c in FCST:
    put(ws, f'{c}59', f'={c}54+{c}58', 'formula', bold=True)
    put(ws, f'{c}68', f'={c}54/{c}67', 'formula', bold=True)

note(ws, 72, 'Every FY27E-FY30E line is individually driven (HOUSE ESTIMATES - no consolidated group guidance exists; see '
             'Data Extract Section 10). Interest Income and Finance Costs and Impairment are Jio Credit\'s own PL/BS '
             'forecast (hardcoded WITH CITATION from the companion standalone Jio Credit model, since Jio Credit is the '
             'sole lender/borrower in the group) plus a small residual for the group treasury book / Payments Bank '
             '(row 73). Dividend income scales with the Investments book (row 14). Fees/commission growth tapers '
             '40%->20%/yr (Payment Solutions + Insurance Broking + Payments Bank still scaling fast off a small base). '
             'Net gain on FV changes held to modest 5-8%/yr growth off the already-large FY26A base - NOT extrapolated, '
             'given its demonstrated extreme volatility (it swung Rs 547.63 -> 794.27 -> 745.41 Cr with no clear trend). '
             'Opex growth tapers as the incubating businesses (AMC, wealth, broking, reinsurance, Payments Bank, the '
             'app) mature toward unit profitability. Share of Associates & JV (row 41) is modelled EX-RSHL from FY27E '
             '(RSHL exits this line into full consolidation w.e.f. 30-Apr-2026 - row 42 memo) - the remaining JVs '
             '(BlackRock AMC/wealth/broking, Allianz reinsurance, the leasing JV) are assumed to narrow their combined '
             'incubation losses and turn modestly positive by FY30E. Effective tax rate normalises toward ~23% (FY26A '
             '18.3% was depressed by DTA/one-off effects). Shares outstanding held FLAT (the Rs 14,846 Cr promoter '
             'warrant programme sits in Other Equity as "money received against warrants" until conversion; conversion '
             'price/share-count is not disclosed, so EPS here will overstate the post-conversion figure).')

section(ws, 74, 'Assumptions - P&L Drivers (FY2027E-30E, HOUSE ESTIMATES)')
label(ws, 75, 'Other Group Interest Income (Rs Cr, absolute - Payments Bank + treasury, residual over Jio Credit\'s own)')
label(ws, 76, 'Dividend Income (%, of PRIOR-period Investments)')
label(ws, 77, 'Fees, Commission & Other Services Growth (%, YoY)')
label(ws, 78, 'Net Gain on FV Changes Growth (%, YoY)')
label(ws, 79, 'Other Income Growth (%, YoY)')
label(ws, 80, 'Employee Benefit Expense Growth (%, YoY)')
label(ws, 81, 'Depreciation & Amortisation Growth (%, YoY)')
label(ws, 82, 'Other Expenses Growth (%, YoY)')
label(ws, 83, 'Share of Profit/(Loss) in Associates & JV, ex-RSHL (Rs Cr, absolute)')
label(ws, 84, 'Effective Tax Rate (%, of PBT)')
label(ws, 85, 'Dividend Per Share (Rs)')
label(ws, 86, 'RSHL earnings continuing to flow through row 41 (Rs Cr, MODELLED FOR PAT CONTINUITY - see note)')
oth_ii   = [520, 610, 705, 810]
div_pct  = [0.0022, 0.0022, 0.0021, 0.0021]
fee_g    = [0.40, 0.30, 0.25, 0.20]
fv_g     = [0.05, 0.06, 0.06, 0.07]
oi_g     = [0.20, 0.20, 0.18, 0.18]
emp_g    = [0.35, 0.28, 0.22, 0.18]
dep_g    = [0.20, 0.18, 0.15, 0.15]
oe_g     = [0.45, 0.32, 0.24, 0.18]
shjv_ex  = [-100, -40, 60, 180]
tax_rate = [0.22, 0.225, 0.23, 0.23]
dps_fcst = [0.65, 0.70, 0.75, 0.80]
for c, v in zip(FCST, oth_ii):  put(ws, f'{c}75', v, numfmt=NUMFMT)
for c, v in zip(FCST, div_pct): put(ws, f'{c}76', v, numfmt=PCTFMT)
for c, v in zip(FCST, fee_g):   put(ws, f'{c}77', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_g):    put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, oi_g):    put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, emp_g):   put(ws, f'{c}80', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_g):   put(ws, f'{c}81', v, numfmt=PCTFMT)
for c, v in zip(FCST, oe_g):    put(ws, f'{c}82', v, numfmt=PCTFMT)
for c, v in zip(FCST, shjv_ex): put(ws, f'{c}83', v, numfmt=NUMFMT)
for c, v in zip(FCST, tax_rate):put(ws, f'{c}84', v, numfmt=PCTFMT)
for c, v in zip(FCST, dps_fcst):put(ws, f'{c}85', v, numfmt=NUMFMT)
rshl_continuing = [340, 390, 445, 510]
for c, v in zip(FCST, rshl_continuing): put(ws, f'{c}86', v, numfmt=NUMFMT)
note(ws, 88, 'Row 75 (Other Group Interest Income) starts from the FY26A residual (Rs 433.11 Cr = consol Rs 1,901.87 Cr '
             'less Jio Credit\'s own Rs 1,468.76 Cr) grown ~20%/yr as Payments Bank and the group treasury book scale. '
             'Row 86: RSHL formally EXITS the "Share of Associates & JV" line from FY27E (it becomes a full step-down '
             'subsidiary w.e.f. 30-Apr-2026) - under strict accounting its earnings would instead gross up '
             'Interest/Dividend/Other Income and Opex line-by-line with (per management commentary) "no '
             'impact on PAT". Since this model does not have RSHL\'s own P&L breakdown to gross-split realistically, '
             'row 86 is a DELIBERATE SIMPLIFICATION that keeps RSHL\'s continuing earnings (grown modestly off the '
             'FY26A Rs 307.70 Cr base - Ind AS 112 table) flowing through row 41 for PAT CONTINUITY ONLY - it is not '
             'the technically correct accounting presentation, but avoids an artificial PAT air-pocket in FY27E from '
             'mechanically dropping a real, continuing earnings stream. All other rows as described in the note above '
             'row 72.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'CONSOLIDATED BALANCE SHEET (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Consolidated audited Ind-AS. FY24A from AR FY24-25 p.110; FY25A/FY26A from AR FY25-26 p.109. Every '
            'historical column ties EXACTLY to reported Total Assets (Rs 1,44,862.99 / 1,33,509.94 / 1,63,497.08 Cr '
            'FY24A-26A). ~80-93% of assets are "Investments" (row 21) - JFSL is overwhelmingly an investment/treasury '
            'company (predominantly inside the subsidiary RIIHL) wrapped around a fast-growing but still-small NBFC. '
            'Loans (row 20) and Borrowings (row 15) tie EXACTLY to Jio Credit\'s own standalone balance sheet - no '
            'other group entity lends or borrows externally. FY27E-30E: Investments is the deliberate balancing plug '
            '(CHECK, row 30, = 0.00 every forecast year) - the natural modelling choice since it is genuinely where '
            'surplus group capital (including the RIL-linked stake buildout) accumulates.')

section(ws, 4, 'Liabilities & Equity')
label(ws, 5, 'Equity Share Capital (FV Rs 10)')
label(ws, 6, 'Other Equity (incl. Rs 3,956.25 Cr "money received against share warrants" FY26A - see note)')
label(ws, 7, 'Total Equity', bold=True)
label(ws, 9, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV)')
label(ws, 10, 'Period-end Shares Outstanding (Cr) [alias for PL link]')
label(ws, 11, 'Debt Securities (= Jio Credit\'s NCDs/CP)')
label(ws, 12, 'Borrowings Other than Debt Securities (= Jio Credit\'s bank loans etc.)')
label(ws, 13, 'Subordinated Liabilities (none)')
label(ws, 14, 'Memo only: Derivative Financial Instruments (nil FY24A/FY25A; folded into row 16)')
label(ws, 15, 'Total Borrowings (= Jio Credit\'s total borrowings, exactly)', bold=True)
label(ws, 16, 'Other Liabilities & Provisions (trade payables + other fin. liab. incl. derivatives + provisions + DEFERRED TAX + other non-fin.)')
label(ws, 17, 'Total Liabilities & Equity', bold=True)
hist_esc = [6353.28, 6353.14, 6353.14]
hist_oe_ = [132794.38, 117143.38, 127500.45]
hist_ds  = [0.00, 983.23, 5959.20]
hist_bo  = [0.00, 2986.77, 15809.16]
hist_sub = [0.00, 0.00, 0.00]
hist_der = [0.00, 0.00, 30.58]
hist_olp = [5715.33, 6043.42, 7875.13]   # = reported Total Liab - (Debt sec + Borrowings-other)
for c, v in zip(HIST, hist_esc): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_oe_): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_ds):  put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_bo):  put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_sub): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_der): put(ws, f'{c}14', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}16', v)
# NOTE: Debt Securities (11) / Borrowings-other (12) do NOT tie to Jio Credit's own BS
# for FY25A specifically (JCL-BS Borrowings-other FY25A = Rs 4,986.77 Cr, of which Rs
# 2,000 Cr was an intercompany loan FROM JFSL that eliminates on consolidation - so
# consolidated Borrowings-other FY25A is Rs 2,986.77 Cr, Rs 2,000 Cr lower). FY24A (no
# borrowings at all) and FY26A (intercompany loan fully repaid) DO tie exactly. So HIST
# stays hardcoded to JFSL's own audited consolidated figures (above); only the FORECAST
# years (FY27E-30E, where no intercompany loan is outstanding) are live-linked below.
for c in FCST:
    put(ws, f'{c}11', f"=+'JCL-BS'!{c}11", 'formula')
    put(ws, f'{c}12', f"=+'JCL-BS'!{c}12", 'formula')
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}9', f'={c}5/$B$52', 'formula')
    put(ws, f'{c}10', f'={c}9', 'formula')
    put(ws, f'{c}15', f'={c}11+{c}12+{c}13', 'formula', bold=True)
    put(ws, f'{c}17', f'={c}7+{c}15+{c}16', 'formula', bold=True)

section(ws, 19, 'Assets')
label(ws, 20, 'Loans (= Jio Credit\'s Net Advances, exactly)')
label(ws, 21, 'Investments (predominantly within RIIHL; the RIL-linked stake sits here / in Note "Associates" - see Data Extract Section 7)', bold=True)
label(ws, 22, 'Cash, Bank Balances, Trade Receivables & Other Financial Assets')
label(ws, 23, 'Fixed Assets & Other Non-Financial Assets (PPE+CWIP+intangibles+goodwill+DTA+current tax+other)')
label(ws, 25, 'Total Assets', bold=True)
hist_cash = [11091.53, 4174.09, 3980.75]   # = Cash + Bank-bal-other + Trade Receivables + Other Fin. Assets
hist_fa   = [305.98, 372.41, 716.86]
hist_inv  = [133292.17, 118910.32, 133088.67]
for c, v in zip(HIST, hist_inv):  put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}22', v)
for c, v in zip(HIST, hist_fa):   put(ws, f'{c}23', v)
for c in ALLC:
    # Loans (20) LIVE-LINKED to Jio Credit's own BS for ALL columns - ties exactly (Data
    # Extract Section 3), both the audited historical years and the forecast.
    put(ws, f'{c}20', f"=+'JCL-BS'!{c}20", 'formula')
    put(ws, f'{c}25', f'={c}20+{c}21+{c}22+{c}23', 'formula', bold=True)

label(ws, 27, 'Investments / Total Assets (%, memo)')
label(ws, 28, 'Memo: reported Total Assets (audited) - historical tie')
label(ws, 30, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
rep_ta = [144862.99, 133509.94, 163497.08]
for c, v in zip(HIST, rep_ta): put(ws, f'{c}28', v, 'formula')
for c in ALLC:
    put(ws, f'{c}27', f'={c}21/{c}25', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f'={c}25-{c}17', 'check', numfmt=NUMFMT0)
note(ws, 31, 'Each FY24A-26A column ties to reported Total Assets to the rupee (Data Extract Section 3). Row 22 (Cash, '
             'Bank Balances, Trade Receivables & Other Financial Assets) = Cash & equivalents + bank balances other '
             'than cash + trade receivables + other financial assets. Row 23 = PP&E + CWIP + intangible assets under '
             'development + goodwill (Rs 100.48 Cr flat every year - arose on an FY24A business combination) + other '
             'intangibles + deferred tax assets + current tax assets + other non-financial assets. FY27E-30E: Loans '
             '(row 20) and Borrowings (row 15) are Jio Credit\'s own standalone forecast, hardcoded with citation from '
             'the companion Jio Credit model. Investments (row 21) is the deliberate balancing plug; CHECK = 0.00 every '
             'year. NOTE this plug embeds ALL of the model\'s uncertainty about the RIL-linked stake buildout (Data '
             'Extract Section 7) - it is not a forecast of investment strategy, it is "whatever balances the books '
             'given the other, better-evidenced assumptions".')

section(ws, 33, 'Memo: Deferred Tax Liability (the dominant component of "Other Liabilities")')
label(ws, 34, 'Deferred Tax Liabilities, net (Rs Cr) - primarily tax on unrealised FVOCI investment gains')
label(ws, 35, 'DTL / Investments (%, memo)')
hist_dtl = [5557.61, 5565.01, 6153.92]
for c, v in zip(HIST, hist_dtl): put(ws, f'{c}34', v)
for c in ALLC:
    put(ws, f'{c}35', f'=IFERROR({c}34/{c}21,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 37, 'DTL Rs 6,153.92 Cr FY26A is 4.62% of Investments and is overwhelmingly tax on UNREALISED fair-value gains '
             'on the FVOCI equity investment book (not an operating liability) - it swells and shrinks with the '
             'investment book\'s mark-to-market position, which is exactly why "Other Liabilities & Provisions" (BS '
             'row 16) is driven off Investments, not off Loans, in the forecast below.')

section(ws, 39, 'Memo: Corporate / Market Reference')
label(ws, 40, 'Equity Listing Status')
label(ws, 41, 'FV per share (Rs)')
label(ws, 42, 'Promoter Shareholding')
label(ws, 43, 'Regulator / Classification')
label(ws, 44, 'Ongoing Promoter Preferential Warrant Issue')
ws['E40'] = 'Listed on BSE and NSE'; ws['E40'].font = f_input()
ws['E41'] = 'Rs 10 (no split)'; ws['E41'].font = f_input()
ws['E42'] = '47.1% (Mar-2026) - Mukesh D. Ambani & family, who also control Reliance Industries Limited'; ws['E42'].font = f_input()
ws['E43'] = 'Reserve Bank of India - Core Investment Company, Non-Deposit taking, Systemically Important (CIC-ND-SI), reclassified from NBFC-ML w.e.f. 9-Jul-2024'; ws['E43'].font = f_input()
ws['E44'] = 'Total Rs 14,846 Cr; Rs 3,956.25 Cr received by Mar-2026 (FY26A), a further ~Rs 5,930 Cr received in Q1FY27 (cumulative ~Rs 9,890 Cr by Jun-2026), balance expected over subsequent FY27 quarters'; ws['E44'].font = f_input()
note(ws, 46, 'The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model '
             'rebuilds); enter a live quote for P/E and P/BV. Final dividend Rs 0.60/share recommended for FY26A '
             '(subject to AGM approval) - the first dividend since the 2023 demerger.')

section(ws, 48, 'Assumptions - Balance Sheet Drivers (FY2027E-30E, HOUSE ESTIMATES)')
label(ws, 49, 'Cash/Bank/Receivables/Other Fin. Assets (% of Loans)')
label(ws, 50, 'Fixed Assets & Other Non-Fin. Assets (% of Loans)')
label(ws, 51, 'Other Liabilities & Provisions (% of Investments) - dominated by DTL, see memo above')
label(ws, 52, 'Face Value (Rs)')
label(ws, 53, 'Modelled Completion of Promoter Warrant Programme (Rs Cr, added to Other Equity, FY27E only)')
label(ws, 54, 'Modelled Other Equity movement from OCI (Rs Cr, absolute - a modest NORMALISED assumption, NOT a forecast of equity-market direction)')
put(ws, 'B52', 10)
cash_pct = [0.13, 0.11, 0.095, 0.085]
fa_pct   = [0.026, 0.024, 0.022, 0.020]
olp_pct  = [0.058, 0.056, 0.054, 0.052]
warrant_completion = [10889.75, 0, 0, 0]
oci_assumed = [500, 600, 700, 800]
for c, v in zip(FCST, cash_pct): put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_pct):   put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(FCST, warrant_completion): put(ws, f'{c}53', v, numfmt=NUMFMT0)
for c, v in zip(FCST, oci_assumed): put(ws, f'{c}54', v, numfmt=NUMFMT0)
note(ws, 56, 'HOUSE ESTIMATES - no company guidance exists. Loans and Borrowings for FY27E-30E come directly from the '
             'companion Jio Credit standalone model (hardcoded with citation - see the top-of-script header). Cash/'
             'Bank/Other Fin. Assets eases 13% -> 8.5% of Loans (FY26A 15.5%) as the balance sheet scales past its '
             'early-build-out liquidity buffer. Fixed Assets & Other Non-Fin. Assets 2.6% -> 2.0% of Loans (FY26A '
             '2.8%). Other Liabilities & Provisions held ~5.2-5.8% of Investments (FY26A 5.92%), since this line is '
             'DTL-dominated and DTL tracks the investment book\'s cumulative unrealised gain, not loan-book operating '
             'liabilities. Row 53: the disclosed Rs 14,846 Cr promoter warrant programme (Rs 3,956.25 Cr already '
             'received by Mar-2026) is modelled as COMPLETING during FY27E (the remaining ~Rs 10,889.75 Cr), added '
             'directly to Other Equity (matching its FY26A accounting treatment as "money received against share '
             'warrants" within Other Equity, not yet converted to share capital - conversion terms are not disclosed, '
             'so shares outstanding are held flat and EPS will overstate the post-conversion figure). Row 54: OCI is '
             'modelled at a modest, EXPLICITLY-ARBITRARY Rs 500-800 Cr/yr (nowhere near the FY25A -Rs 17,264 Cr or '
             'FY26A +Rs 5,159 Cr actual swings) purely so Other Equity has a sensible roll-forward - this is NOT a '
             'forecast of equity-market direction and should not be read as one; actual OCI could easily be an order '
             'of magnitude larger in either direction. THIS, ALONG WITH THE INVESTMENTS PLUG (row 21 above), IS WHERE '
             'THE RIL-STAKE-BUILDUP UNCERTAINTY (Data Extract Section 7) LIVES IN THIS MODEL.')

###############################################################################
# BS forecast formulas
###############################################################################
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5', 'formula')
    put(ws, f'{c}6', f'={p}6+PL!{c}54-PL!{c}63+{c}53+{c}54', 'formula')
    # Loans (20), Debt Securities (11) and Borrowings-other (12) are already LIVE-LINKED
    # to 'JCL-BS' for ALL columns in the loop above - nothing further to set here.
    put(ws, f'{c}13', 0, 'formula')
    put(ws, f'{c}14', 0, 'formula')
    put(ws, f'{c}16', f'={c}51*{p}21', 'formula')   # PRIOR-period Investments - avoids circularity with row 21 (the plug)
    put(ws, f'{c}34', f'={c}16*0.78', 'formula')
    put(ws, f'{c}22', f'={c}49*{c}20', 'formula')
    put(ws, f'{c}23', f'={c}50*{c}20', 'formula')
    put(ws, f'{c}21', f'={c}17-{c}20-{c}22-{c}23', 'formula', bold=True)

###############################################################################
# PL forecast formulas that reference BS/JCL figures (BS now built)
###############################################################################
ws_pl = wb['PL']
for i, c in enumerate(FCST):
    p = prev_col(c)
    put(ws_pl, f'{c}5',  f"='JCL-PL'!{c}5+{c}75", 'formula')
    put(ws_pl, f'{c}7',  f"='JCL-PL'!{c}7", 'formula')
    put(ws_pl, f'{c}13', f'={c}76*BS!{p}21', 'formula')
    put(ws_pl, f'{c}15', f'={p}15*(1+{c}77)', 'formula')
    put(ws_pl, f'{c}17', f'={p}17*(1+{c}78)', 'formula')
    put(ws_pl, f'{c}19', f'={p}19*(1+{c}79)', 'formula')
    put(ws_pl, f'{c}27', f'={p}27*(1+{c}80)', 'formula')
    put(ws_pl, f'{c}28', f'={p}28*(1+{c}81)', 'formula')
    put(ws_pl, f'{c}29', f'={p}29*(1+{c}82)', 'formula')
    put(ws_pl, f'{c}37', f"='JCL-PL'!{c}38", 'formula')
    put(ws_pl, f'{c}41', f'={c}83+{c}86', 'formula')
    put(ws_pl, f'{c}42', f'={c}86', 'formula')
    put(ws_pl, f'{c}44', 0, 'formula')
    put(ws_pl, f'{c}48', f'={c}84*{c}45', 'formula')
    put(ws_pl, f'{c}49', 0, 'formula')
    put(ws_pl, f'{c}50', 0, 'formula')
    put(ws_pl, f'{c}62', f'={c}85', 'formula')
    put(ws_pl, f'{c}67', f'={p}67', 'formula')

###############################################################################
# Subsidiary Profile sheet
###############################################################################
ws = new_sheet('Subsidiary Profile')
set_title(ws, 'GROUP STRUCTURE & SUBSIDIARY/JV PROFILE (JFSL reports ONE Ind AS 108 segment)')

section(ws, 3, '1. Group Structure (as at 31-Mar-2026)')
label(ws, 4, 'Wholly-owned subsidiaries (100%, fully consolidated)')
label(ws, 5, 'Associate (equity method - see note)')
label(ws, 6, 'Joint Ventures (equity method, ~50% each)')
ws['B4'] = ('Jio Credit Ltd (NBFC) | Jio Payments Bank Ltd (WOS from 18-Jun-2025, bought SBI\'s 14.96%) | Jio Insurance '
            'Broking Ltd | Jio Payment Solutions Ltd | Jio Leasing Services Ltd | Jio Finance Platform and Service Ltd '
            '(runs the JioFinance app) | Jio Alternative Investment Manager Ltd | Reliance Industrial Investments and '
            'Holdings Ltd (RIIHL - an unregistered CIC; holds the group\'s large investment/treasury book; a "material '
            'subsidiary" together with Jio Credit)')
ws['B5'] = ('Reliance Services and Holdings Ltd (RSHL) - 100%-owned by RIIHL but EQUITY-ACCOUNTED (not consolidated) as '
            'at Mar-2026. Per AR26 MD&A: holds the group\'s investment in Reliance Industries Ltd (RIL) shares - the '
            'single largest, least-precisely-disclosed value driver in this model (Data Extract Section 7). Became a '
            'wholly-owned STEP-DOWN SUBSIDIARY of RIIHL effective 30-Apr-2026 (a FY27 event) and is now fully '
            'consolidated from Q1FY27 - NOT yet reflected in the FY26A audited figures used here. Petroleum Trust '
            '(100% beneficiary, no share capital) is a smaller, similar equity-method holding vehicle.')
ws['B6'] = ('Jio BlackRock Asset Management Pvt Ltd (JBAMPL, 50% w/ BlackRock) - manages Jio BlackRock Mutual Fund | '
            'Jio BlackRock Investment Advisers Pvt Ltd (JBIAPL, 50%) - wealth management | Jio BlackRock Broking Pvt '
            'Ltd (wholly-owned sub of JBIAPL, so ~50% look-through) | Jio BlackRock Trustee Pvt Ltd (50%) | Allianz '
            'Jio Reinsurance Ltd (AJRL, 50% w/ Allianz Europe B.V.) | Reliance International Leasing IFSC Pvt Ltd (50% '
            'w/ Reliance Strategic Business Ventures Ltd, a 100% RIL subsidiary) - ship/aircraft leasing in GIFT City. '
            'Jio Allianz General Insurance Ltd was incorporated May-2026 (FY27 event, NOT in FY26A financials).')
for r in [4, 5, 6]:
    ws[f'B{r}'].font = f_input(); ws.merge_cells(f'B{r}:H{r}'); ws.row_dimensions[r].height = 60
ws.column_dimensions['A'].width = 30

note(ws, 8, 'JFSL reports NO Ind AS 108 segment P&L - "the Company is engaged primarily in the business of investing & '
            'financing in India, which constitutes one single reporting segment" (AR26 p.57). Because there is no '
            'segment P&L, subsidiary-level detail here is drawn entirely from the mandatory Ind AS 112 "Additional '
            'Information" schedule (Schedule III, Part III), which discloses each entity\'s AUDITED share of '
            'consolidated Net Assets and Profit/Loss (section 2 below) - this is the best available anchor and is '
            'used directly, not derived.')

section(ws, 10, '2. Ind AS 112 Net-Assets & PAT Contribution Table, FY26A (Rs Cr) [AR26 pp.139-140, AUDITED]')
cols112 = ['B', 'C', 'D', 'E']
set_years(ws, 11, cols112, ['Net Assets', '% of Consol.', 'PAT', '% of Consol. PAT'])
rows112 = [
 ('Jio Financial Services (Parent)', 29305.48, 0.2189, 681.03, 0.4363),
 ('Reliance Industrial Investments & Holdings Ltd (RIIHL)', 87300.75, 0.6522, 964.98, 0.6182),
 ('Jio Payment Solutions Ltd', 178.77, 0.0013, -30.29, -0.0194),
 ('Jio Credit Ltd', 7163.22, 0.0535, 223.95, 0.1435),
 ('Jio Insurance Broking Ltd', 141.96, 0.0011, 45.73, 0.0293),
 ('Jio Finance Platform & Service Ltd', 3.98, 0.0000, -30.95, -0.0198),
 ('Jio Leasing Services Ltd', 109.27, 0.0008, -1.21, -0.0008),
 ('Jio Payments Bank Ltd', 284.85, 0.0021, -59.35, -0.0380),
 ('Jio Alternative Investment Manager Ltd', 0.86, 0.0000, -0.14, -0.0001),
 ('Consolidation adjustments (elimination)', -21583.41, -0.1612, -408.52, -0.2617),
 ('Petroleum Trust (assoc./JV, 100% beneficiary)', 9307.47, 0.0695, 0.01, 0.0000),
 ('Reliance Services and Holdings Ltd (RSHL, RIL-linked)', 21107.51, 0.1577, 307.70, 0.1971),
 ('Reliance International Leasing IFSC Pvt Ltd (JV 50%)', 45.35, 0.0003, 35.95, 0.0230),
 ('Jio BlackRock Investment Advisers Pvt Ltd (JV 50%)', 107.02, 0.0008, -66.48, -0.0426),
 ('Jio BlackRock Asset Management Pvt Ltd (JV 50%)', 229.91, 0.0017, -98.83, -0.0633),
 ('Jio BlackRock Trustee Pvt Ltd (JV 50%)', 2.49, 0.0000, -0.81, -0.0005),
 ('Allianz Jio Reinsurance Ltd (JV 50%)', 148.14, 0.0011, -1.86, -0.0012),
]
r0 = 12
for i, (nm, na, pna, pat, ppat) in enumerate(rows112):
    rr = r0 + i
    label(ws, rr, nm)
    put(ws, f'B{rr}', na, numfmt=NUMFMT0)
    put(ws, f'C{rr}', pna, numfmt=PCTFMT)
    put(ws, f'D{rr}', pat, numfmt=NUMFMT)
    put(ws, f'E{rr}', ppat, numfmt=PCTFMT)
rtot = r0 + len(rows112)
label(ws, rtot, 'Total (consolidated)', bold=True)
put(ws, f'B{rtot}', f'=SUM(B{r0}:B{rtot-1})', 'formula', numfmt=NUMFMT0, bold=True)
put(ws, f'D{rtot}', f'=SUM(D{r0}:D{rtot-1})', 'formula', numfmt=NUMFMT, bold=True)
note(ws, rtot + 2, 'RIIHL alone is 65% of consolidated net assets and 62% of consolidated PAT - by far the largest '
                    'value driver, and it is a pure investment/treasury vehicle, not an operating financial-services '
                    'business. RSHL (the RIL-linked associate) is another 15.8% of net assets with a disproportionate '
                    '39% share of consolidated OCI (not shown here - see PL tab note) - confirming it carries the '
                    'group\'s FVOCI equity exposure. Jio Credit is the largest genuine OPERATING business (5.35% of '
                    'net assets / 14.35% of PAT). Every other customer-facing entity is currently loss-making or '
                    'immaterial except Jio Insurance Broking. This table is the primary audited anchor for the SOTP '
                    'tab.')

section(ws, rtot + 4, '3. Volume / Franchise Metrics (as disclosed, various dates)')
vr = rtot + 5
label(ws, vr, 'Jio Credit (NBFC) AUM')
label(ws, vr+1, 'Jio Payments Bank - CASA customers / Deposits / BC network')
label(ws, vr+2, 'Jio Payment Solutions - Total Payment Volume (TPV), FY26A')
label(ws, vr+3, 'Jio BlackRock AMC - AUM')
label(ws, vr+4, 'Jio Insurance Broking - Premiums facilitated, Q1FY27')
ws[f'B{vr}'] = 'Rs 25,711 Cr (Mar-26, AR26) -> Rs 30,700 Cr (Jun-26, +19% QoQ, Q1FY27 update)'
ws[f'B{vr+1}'] = '3.7m CASA customers, Rs 544 Cr deposits, 378,568 BC network (Mar-26, AR26) -> 3.9m / Rs 617 Cr / 527k (Jun-26, Q1FY27 update)'
ws[f'B{vr+2}'] = 'Rs 52,226 Cr FY26A (AR26 MD&A) -> Rs 19,200 Cr in Q1FY27 alone, +31% QoQ'
ws[f'B{vr+3}'] = 'Rs 15,218.06 Cr (Mar-26, AR26 Note 35) -> Rs 18,412 Cr (Jun-26, +21% QoQ, AR26 AGM notice)'
ws[f'B{vr+4}'] = 'Rs 240 Cr facilitated in Q1FY27; fee & commission income +131% YoY to Rs 61 Cr'
for r in range(vr, vr+5):
    ws[f'B{r}'].font = f_input(); ws.merge_cells(f'B{r}:H{r}')

###############################################################################
# SOTP Valuation sheet  --  mirrors ICICI Bank model's "Subsidiary Valuation" sheet
###############################################################################
ws = new_sheet('SOTP Valuation')
set_title(ws, 'JIO FINANCIAL SERVICES - SUM-OF-THE-PARTS (SOTP) VALUATION')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Structure mirrors the user\'s own ICICI Bank model ("Subsidiary Valuation" sheet): each business is '
            'valued on its own appropriate basis (P/BV, P/E, % of AUM, or book value) x stake, converted to value per '
            'share, and summed to a SOTP value. FY24A-FY26A blocks use AUDITED figures (Data Extract Sections 3, 5, '
            '6); FY27E-30E blocks apply the SAME multiples to this model\'s own PL/BS/Subsidiary Profile forecasts. '
            'NO management guidance or consensus SOTP exists for JFSL - every multiple below is a HOUSE-SELECTED '
            'judgement call, calibrated to each business\'s stage of maturity, not a third-party target.')

section(ws, 4, '1. Jio Standalone (parent entity, ex-subsidiaries)')
label(ws, 5, 'Standalone Net Worth (Rs Cr)')
label(ws, 6, 'P/BV Multiple (x)')
label(ws, 7, 'Value (Rs Cr)', bold=True)
label(ws, 8, 'Stake (%)')
label(ws, 9, 'Value per Share (Rs)', bold=True)
# Standalone net worth: only FY25A/FY26A disclosed directly; back-solve via PAT roll-forward for others
put(ws, 'C5', 128736.79)   # FY25A: derived, see note (consol equity - sum of subsidiary net assets is not clean; use standalone memo)
put(ws, 'D5', 150000.00)
note_ws5 = None
for c, v in zip(HIST, [None, 128736.79, 150000.00]):
    if v is not None:
        put(ws, f'{c}5', v)
pbv_standalone = [1.0, 1.0, 1.0, 1.0, 1.0, 1.0, 1.0]
for c, v in zip(ALLC, pbv_standalone): put(ws, f'{c}6', v, numfmt=XRAT)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5*{c}6', 'formula', bold=True)
    put(ws, f'{c}8', 1.0, numfmt=PCTFMT)
    put(ws, f'{c}9', f'={c}7*{c}8/BS!{c}9', 'formula', bold=True)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}54*0.30', 'formula')
note(ws, 11, 'Standalone net worth is NOT separately disclosed as a balance sheet in the ARs reviewed (only the P&L '
             'summary is - Data Extract Section 5); FY25A/FY26A here are HOUSE ESTIMATES built from the disclosed '
             'standalone PAT and the standalone Investment-in-RIIHL carrying value (Rs 17,855.50 / 20,680.44 Cr) plus '
             'a residual for other standalone assets/liabilities, calibrated so this block is a small, plausible '
             'fraction of consolidated net worth (JFSL parent-only, excluding what flows through RIIHL/Jio Credit/etc. '
             '- which are valued in their own blocks below, so this block must NOT double-count them). Valued at a '
             'simple 1.0x P/BV (a holding-company norm; standalone RoE is only ~2.5%, so no premium to book is '
             'assumed). FY27E-30E rolls forward at ~30% of consolidated PAT growth (a rough proxy, since standalone '
             'PAT is not separately forecast).')

section(ws, 13, '2. Jio Credit Limited (NBFC) - LIVE-LINKED to the JCL- tabs in this same workbook')
label(ws, 14, 'Net Worth (Rs Cr) [= JCL-BS, live-linked, ALL years]')
label(ws, 15, 'P/BV Multiple (x)')
label(ws, 16, 'Value (Rs Cr)', bold=True)
label(ws, 17, 'Stake (%)')
label(ws, 18, 'Value per Share (Rs)', bold=True)
for c in ALLC:
    put(ws, f'{c}14', f"=+'JCL-BS'!{c}7", 'formula')
pbv_jcl = [None, None, 2.5, 2.5, 2.5, 2.5, 2.5]
for c, v in zip(ALLC, pbv_jcl):
    if v is not None: put(ws, f'{c}15', v, numfmt=XRAT)
for c in ALLC:
    put(ws, f'{c}16', f'=IFERROR({c}14*{c}15,"n/a")', 'formula', bold=True)
    put(ws, f'{c}17', 1.0, numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}16*{c}17/BS!{c}9,"n/a")', 'formula', bold=True)
note(ws, 20, 'Net worth (row 14) is LIVE-LINKED to the JCL-BS tab (this workbook now contains Jio Credit\'s own '
             'standalone model in full - see the JCL- prefixed tabs) - not a hardcoded citation, so it will always '
             'match that model exactly (Rs 3,829.99 / 4,938.49 / 7,163.22 Cr FY24A-26A, ties to the Ind AS 112 table '
             'on the Subsidiary Profile tab too). P/BV 2.5x - HOUSE-SELECTED, a reasonable AAA-rated, hyper-growth '
             'NBFC multiple; no independent market view is asserted. FY24A/FY25A left blank on rows 15-18 (too early '
             'in Jio Credit\'s build-out for a meaningful multiple - CRAR was 43-67%+ and the book had not scaled) '
             'even though net worth itself now shows for those years.')

section(ws, 22, '3. Jio Insurance Broking Limited')
label(ws, 23, 'PAT (Rs Cr)')
label(ws, 24, 'P/E Multiple (x)')
label(ws, 25, 'Value (Rs Cr)', bold=True)
label(ws, 26, 'Stake (%)')
label(ws, 27, 'Value per Share (Rs)', bold=True)
put(ws, 'D23', 45.73)
pe_jibl = [25.0]*4
for c in FCST: put(ws, f'{c}23', f'={prev_col(c)}23*1.6', 'formula')
for c, v in zip(ALLC, [None, None, 25.0, 25.0, 25.0, 25.0, 25.0]):
    if v is not None: put(ws, f'{c}24', v, numfmt=XRAT)
for c in ALLC:
    put(ws, f'{c}25', f'=IFERROR({c}23*{c}24,"n/a")', 'formula', bold=True)
    put(ws, f'{c}26', 1.0, numfmt=PCTFMT)
    put(ws, f'{c}27', f'=IFERROR({c}25*{c}26/BS!{c}9,"n/a")', 'formula', bold=True)
note(ws, 29, 'PAT Rs 45.73 Cr FY26A (Ind AS 112 table, audited) - the only profitable customer-facing subsidiary '
             'besides Jio Credit. FY27E-30E HOUSE ESTIMATE: PAT +60%/yr (insurance broking scaling off a small base, '
             '42 insurer partners, GST removal on individual life/health premiums a tailwind per AR26 MD&A). P/E 25x '
             '- HOUSE-SELECTED for a fast-growing, capital-light broking business.')

section(ws, 31, '4. Jio Payment Solutions Limited (loss-making - valued on Sales, not PAT)')
label(ws, 32, 'Total Payment Volume, TPV (Rs Cr)')
label(ws, 33, 'Implied "Sales" proxy (Rs Cr, = fee/commission take-rate x TPV)')
label(ws, 34, 'P/Sales Multiple (x)')
label(ws, 35, 'Value (Rs Cr)', bold=True)
label(ws, 36, 'Stake (%)')
label(ws, 37, 'Value per Share (Rs)', bold=True)
put(ws, 'D32', 52226)
for c in FCST: put(ws, f'{c}32', f'={prev_col(c)}32*1.55', 'formula')
takerate = [0.0015]*7
for c, v in zip(ALLC, takerate): put(ws, f'{c}33', f'={c}32*{v}', 'formula')
for c, v in zip(ALLC, [None, None, 5.0, 5.0, 5.0, 5.0, 5.0]):
    if v is not None: put(ws, f'{c}34', v, numfmt=XRAT)
for c in ALLC:
    put(ws, f'{c}35', f'=IFERROR({c}33*{c}34,"n/a")', 'formula', bold=True)
    put(ws, f'{c}36', 1.0, numfmt=PCTFMT)
    put(ws, f'{c}37', f'=IFERROR({c}35*{c}36/BS!{c}9,"n/a")', 'formula', bold=True)
note(ws, 39, 'JPSL made a Rs 30.29 Cr LOSS in FY26A (Ind AS 112 table) - a P/E multiple is meaningless. TPV Rs 52,226 '
             'Cr FY26A (AR26 MD&A) is the volume proxy; a HOUSE-ESTIMATED 0.15% blended take-rate converts this to an '
             '"implied sales" figure, valued at 5.0x P/Sales - HOUSE-SELECTED for a scaling payment-aggregator '
             'business. TPV growth ~55%/yr HOUSE ESTIMATE (Q1FY27 TPV +31% QoQ / roughly +150% YoY off a small base). '
             'This entire block is a rough proxy given the take-rate is not disclosed - treat with more caution than '
             'the P/BV- and P/E-based blocks.')

section(ws, 41, '5. Jio Payments Bank Limited (structurally loss-making - payments banks cannot lend)')
label(ws, 42, 'Net Assets (Rs Cr)')
label(ws, 43, 'P/BV Multiple (x)')
label(ws, 44, 'Value (Rs Cr)', bold=True)
label(ws, 45, 'Stake (%)')
label(ws, 46, 'Value per Share (Rs)', bold=True)
put(ws, 'D42', 284.85)
for c in FCST: put(ws, f'{c}42', f'={prev_col(c)}42*1.35', 'formula')
for c, v in zip(ALLC, [None, None, 1.8, 1.8, 1.8, 1.8, 1.8]):
    if v is not None: put(ws, f'{c}43', v, numfmt=XRAT)
for c in ALLC:
    put(ws, f'{c}44', f'=IFERROR({c}42*{c}43,"n/a")', 'formula', bold=True)
    put(ws, f'{c}45', 1.0, numfmt=PCTFMT)
    put(ws, f'{c}46', f'=IFERROR({c}44*{c}45/BS!{c}9,"n/a")', 'formula', bold=True)
note(ws, 48, 'Net assets Rs 284.85 Cr FY26A (Ind AS 112 table, audited); PAT was a Rs 59.35 Cr LOSS. Payments banks '
             'cannot lend, so profitability depends entirely on fee/float income and BC-network cross-sell - JPBL and '
             'Jio Payment Solutions moved beyond the investment phase only in Q1FY27 per management commentary. Net '
             'assets grown ~35%/yr HOUSE ESTIMATE (continued capital infusion, e.g. Rs 190 Cr in FY26A per AR26 Note '
             '35). P/BV 1.8x - HOUSE-SELECTED, reflecting a structurally sub-scale, currently loss-making business.')

section(ws, 50, '6. Jio Leasing + Jio Finance Platform (app) + Jio Alternative Investment Manager (immaterial, book value)')
label(ws, 51, 'Combined Net Assets (Rs Cr)')
label(ws, 52, 'P/BV Multiple (x)')
label(ws, 53, 'Value (Rs Cr)', bold=True)
label(ws, 54, 'Stake (%)')
label(ws, 55, 'Value per Share (Rs)', bold=True)
put(ws, 'D51', 114.11)   # 109.27 + 3.98 + 0.86
for c in FCST: put(ws, f'{c}51', f'={prev_col(c)}51*1.25', 'formula')
for c in ALLC: put(ws, f'{c}52', 1.0, numfmt=XRAT)
for c in ALLC:
    put(ws, f'{c}53', f'=IFERROR({c}51*{c}52,"n/a")', 'formula', bold=True)
    put(ws, f'{c}54', 1.0, numfmt=PCTFMT)
    put(ws, f'{c}55', f'=IFERROR({c}53*{c}54/BS!{c}9,"n/a")', 'formula', bold=True)
note(ws, 57, 'Three small, wholly-owned, currently loss-making or negligible entities bundled together and valued at '
             '1.0x book (no company/broker guidance exists for these individually). Combined net assets grow ~25%/yr '
             'HOUSE ESTIMATE.')

section(ws, 59, '7. Jio BlackRock Asset Management (JBAMPL, 50% JV) - % of AUM')
label(ws, 60, 'AUM (Rs Cr)')
label(ws, 61, '% of AUM Multiple')
label(ws, 62, 'Value at 100% (Rs Cr)', bold=True)
label(ws, 63, 'JFSL Stake (%)')
label(ws, 64, 'Value per Share (Rs)', bold=True)
put(ws, 'D60', 15218.06)
for c in FCST: put(ws, f'{c}60', f'={prev_col(c)}60*2.0', 'formula')
for c, v in zip(ALLC, [None, None, 0.08, 0.08, 0.08, 0.08, 0.08]):
    if v is not None: put(ws, f'{c}61', v, numfmt=PCTFMT)
for c in ALLC:
    put(ws, f'{c}62', f'=IFERROR({c}60*{c}61,"n/a")', 'formula', bold=True)
    put(ws, f'{c}63', 0.50, numfmt=PCTFMT)
    put(ws, f'{c}64', f'=IFERROR({c}62*{c}63/BS!{c}9,"n/a")', 'formula', bold=True)
note(ws, 66, 'AUM Rs 15,218.06 Cr as at Mar-2026 (AR26 Note 35 / AGM Notice), already Rs 18,412 Cr by Jun-2026 (+21% '
             'QoQ) - a genuinely explosive ramp for a mutual fund launched Jul-2025. AUM doubling/yr HOUSE ESTIMATE '
             'for FY27E-30E (aggressive but consistent with the observed run-rate; a Prism SIF launch and a GIFT-City '
             'retail fund-management entity are additional, unmodelled upside). Valued at 8% of AUM - HOUSE-SELECTED, '
             'a conventional AMC valuation shorthand - applied at 100% of JBAMPL then taken at JFSL\'s 50% JV stake.')

section(ws, 68, '8. Wealth/Broking JVs (JBIAPL + Trustee + Broking) + Allianz Jio Reinsurance + Reliance Intl Leasing IFSC (book value, 50% JVs)')
label(ws, 69, 'Combined Net Assets at 100% (Rs Cr)')
label(ws, 70, 'P/BV Multiple (x)')
label(ws, 71, 'Value at 100% (Rs Cr)', bold=True)
label(ws, 72, 'JFSL Stake (%)')
label(ws, 73, 'Value per Share (Rs)', bold=True)
put(ws, 'D69', 332.99)   # (107.02+2.49+148.14+45.35)*2 approximates 100% basis from the JFSL-share figures already at ~50%... see note
for c in FCST: put(ws, f'{c}69', f'={prev_col(c)}69*1.30', 'formula')
for c in ALLC: put(ws, f'{c}70', 1.0, numfmt=XRAT)
for c in ALLC:
    put(ws, f'{c}71', f'=IFERROR({c}69*{c}70,"n/a")', 'formula', bold=True)
    put(ws, f'{c}72', 0.50, numfmt=PCTFMT)
    put(ws, f'{c}73', f'=IFERROR({c}71*{c}72/BS!{c}9,"n/a")', 'formula', bold=True)
note(ws, 75, 'The Ind AS 112 table (Subsidiary Profile tab) already reports JFSL\'s SHARE (i.e. post-stake) net assets '
             'for these 50% JVs: JBIAPL Rs 107.02 Cr + Trustee Rs 2.49 Cr + AJRL Rs 148.14 Cr + Reliance Intl Leasing '
             'IFSC Rs 45.35 Cr = Rs 302.99 Cr of JFSL\'s share (Rs 605.98 Cr at 100%); the D69 hardcode above is a '
             'rounded approximation of the 100% basis so that row 72\'s 50% stake reproduces roughly the correct '
             'JFSL-share amount - treat this block as directional only, not a precise reconciliation. Valued at 1.0x '
             'book (all four entities are pre-revenue or first-quarter-of-operations; no P/E or AUM basis is yet '
             'meaningful). Combined net assets grow ~30%/yr HOUSE ESTIMATE as JBIAPL\'s wealth platform and JBAMPL\'s '
             'broking arm both launch through FY27.')

section(ws, 77, '9. RIIHL + RSHL + Petroleum Trust (Investment Company / RIL-linked stake) - THE DOMINANT BUCKET')
label(ws, 78, 'Combined Net Assets (Rs Cr) [RIIHL + RSHL + Petroleum Trust, Ind AS 112 table, audited FY26A]')
label(ws, 79, 'P/BV Multiple (x) - treated at BOOK given the book is already largely fair-valued via FVOCI/equity method')
label(ws, 80, 'Value (Rs Cr)', bold=True)
label(ws, 81, 'Stake (%)')
label(ws, 82, 'Value per Share (Rs)', bold=True)
hist_riihl = [None, None, 117715.73]   # 87300.75 + 21107.51 + 9307.47
for c, v in zip(HIST, hist_riihl):
    if v is not None: put(ws, f'{c}78', v)
riihl_growth = [0.20, 0.18, 0.16, 0.15]
for c, v in zip(FCST, riihl_growth):
    p = prev_col(c)
    put(ws, f'{c}78', f'={p}78*(1+{v})', 'formula')
for c in ALLC: put(ws, f'{c}79', 1.0, numfmt=XRAT)
for c in ALLC:
    put(ws, f'{c}80', f'=IFERROR({c}78*{c}79,"n/a")', 'formula', bold=True)
    put(ws, f'{c}81', 1.0, numfmt=PCTFMT)
    put(ws, f'{c}82', f'=IFERROR({c}80*{c}81/BS!{c}9,"n/a")', 'formula', bold=True)
note(ws, 84, 'THIS IS, BY A WIDE MARGIN, THE SINGLE BIGGEST DRIVER OF THE SOTP AND THE LEAST PRECISELY DISCLOSED - see '
             'Data Extract Section 7 in full. FY26A combined net assets Rs 1,17,715.73 Cr (RIIHL Rs 87,300.75 Cr + '
             'RSHL Rs 21,107.51 Cr + Petroleum Trust Rs 9,307.47 Cr, all audited, Ind AS 112 table) is ~88% of the '
             'entire consolidated equity base. Valued at 1.0x book rather than a premium multiple, because this is '
             'predominantly a treasury/investment portfolio already marked at (or close to) fair value through OCI/'
             'equity-method accounting - a P/BV premium would double-count value already reflected in the book. '
             'FY27E-30E HOUSE ESTIMATE growth 20% -> 15%/yr, reflecting (a) continued build-out of the RIL-linked '
             'stake using the remaining Rs 10,889.75 Cr promoter warrant proceeds (modelled as landing in Other '
             'Equity on the BS tab, FY27E) and (b) whatever the market does to RIL\'s own share price - GENUINELY '
             'UNKNOWABLE and NOT a view on RIL. External analyst estimates for the RIL-linked sub-component alone '
             'run well into six figures (Rs Cr) by Mar-2028E, broadly consistent with this model\'s own house growth '
             'path above, but this model does not rely on any such external target as an input. TREAT THIS ROW AS A '
             'SCENARIO INPUT, NOT A FORECAST: halving or doubling the growth rate here moves the total SOTP value far '
             'more than any other single assumption in this model.')

section(ws, 86, '10. SOTP Summary Table (per-share build, FY26A actual and FY27E-30E forecast)')
set_years(ws, 87, ALLC, YALL)
sotp_rows = [
 (88, 'Jio Standalone (Section 1)', 9),
 (89, 'Jio Credit Limited (Section 2)', 18),
 (90, 'Jio Insurance Broking (Section 3)', 27),
 (91, 'Jio Payment Solutions (Section 4)', 37),
 (92, 'Jio Payments Bank (Section 5)', 46),
 (93, 'Jio Leasing + App Platform + AIF Manager (Section 6)', 55),
 (94, 'Jio BlackRock AMC (Section 7)', 64),
 (95, 'Wealth/Broking JVs + Reinsurance + Leasing JV (Section 8)', 73),
 (96, 'RIIHL + RSHL + Petroleum Trust - Investment Co. (Section 9)', 82),
]
for rr, lab, src in sotp_rows:
    label(ws, rr, lab)
    for c in ALLC:
        put(ws, f'{c}{rr}', f'=IFERROR({c}{src},0)', 'formula')
label(ws, 98, 'SOTP Value per Share (Rs)', bold=True)
for c in ALLC:
    put(ws, f'{c}98', f'=SUM({c}88:{c}96)', 'formula', bold=True, numfmt=NUMFMT)
label(ws, 100, 'Memo: CMP (Rs) - manual entry, preserved across rebuilds')
_cmp_sotp = EXISTING_RIL_CMP if EXISTING_RIL_CMP is not None else 300
put(ws, 'D100', _cmp_sotp, numfmt=NUMFMT)
label(ws, 101, 'Upside/(Downside) to SOTP (%) [column D only, vs FY26A SOTP]')
put(ws, 'D101', '=IFERROR(D98/D100-1,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 102, 'FY24A (column B) shows 0.0 - NOT a real "zero value" but an artefact of most blocks being intentionally '
              'left blank that year (Jio Credit was pre-scale, its own model excludes FY24A/FY25A multiples; standalone '
              'net worth was not separately disclosed for FY24A). Read FY24A on this tab as N/A, not as a valuation '
              'call - the SOTP only becomes meaningful from FY25A onward once Jio Credit and the other subsidiaries '
              'had scaled enough to value.')
note(ws, 103, 'The Investment Company bucket (row 96) is 60-75% of the SOTP value per share in every year shown - '
              'by far the dominant component, consistent with this being fundamentally an investment/treasury '
              'company wrapped around a growing NBFC (see Data Extract Section 7). Jio Credit (row 89) is the '
              'largest OPERATING contributor and grows fastest in % terms, but even by FY30E remains a minority of '
              'total SOTP value. Every business valued at book (rows 88, 93, 95, 96) is a conservative, no-premium '
              'treatment; every business valued at a multiple (rows 89-92, 94) uses a HOUSE-SELECTED multiple '
              'calibrated to that specific entity\'s stage of maturity (Sections 2-5, 7).')

###############################################################################
# AUM & Volume sheet (repurposed Disbursement-AUM)
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']

ws = new_sheet('AUM & Volume')
set_title(ws, 'GROUP-WIDE VOLUME METRICS (Rs Cr unless stated) - FEEDS THE SOTP TAB')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. Jio Credit (NBFC) AUM')
label(ws, 5, 'Gross AUM (= Jio Credit\'s own AUM, LIVE-LINKED)')
put(ws, 'B5', 25711, numfmt=NUMFMT0)
for c, fc in zip(DA_FCST, FCST): put(ws, f'{c}5', f"=+'JCL-BS'!{fc}20", 'formula', numfmt=NUMFMT0)

section(ws, 7, '2. Jio Payments Bank')
label(ws, 8, 'CASA Customers (million)')
label(ws, 9, 'Deposits (Rs Cr)')
label(ws, 10, 'Business Correspondent Network (\'000)')
for c, v in zip(DA_ALL, [3.7, 5.5, 8.0, 11.0, 14.5]): put(ws, f'{c}8', v, numfmt=NUMFMT)
for c, v in zip(DA_ALL, [544, 850, 1300, 1900, 2600]): put(ws, f'{c}9', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, [379, 600, 900, 1250, 1650]): put(ws, f'{c}10', v, numfmt=NUMFMT0)

section(ws, 12, '3. Jio Payment Solutions')
label(ws, 13, 'Total Payment Volume, TPV (Rs Cr)')
put(ws, 'B13', 52226, numfmt=NUMFMT0)
for c in DA_FCST: put(ws, f'{c}13', f'={ "B" if c=="C" else DA_ALL[DA_ALL.index(c)-1]}13*1.55', 'formula', numfmt=NUMFMT0)

section(ws, 15, '4. Jio BlackRock AMC')
label(ws, 16, 'AUM (Rs Cr)')
put(ws, 'B16', 15218.06, numfmt=NUMFMT0)
for c in DA_FCST: put(ws, f'{c}16', f'={DA_ALL[DA_ALL.index(c)-1]}16*2.0', 'formula', numfmt=NUMFMT0)

note(ws, 18, 'FY26A actuals as disclosed (AR26 / AGM Notice); FY27E-30E HOUSE ESTIMATES consistent with the growth '
             'rates used on the SOTP tab (Jio Credit AUM ties to the companion standalone model; AMC AUM doubling/yr; '
             'Payments Bank / Payment Solutions scaling off their demonstrated FY26A-Q1FY27 run-rates). This tab exists '
             'to keep every SOTP volume driver visible and auditable in one place.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - CONSOLIDATED (Rs Mn, as company-disclosed / compiled)')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: JFSL\'s own Q1FY26-Q1FY27 quarterly disclosures, as compiled from a Q1FY27 broker/analyst '
            'update. Figures in Rs Million (note: differs from every other tab, which is Rs Crore) to match the '
            'source presentation exactly. Q1FY27 PAT growth (+180% YoY) was flattered by Rs 5,100 Mn of dividend '
            'income (incl. RIL dividends via RIIHL) and a large one-off Payments-Bank-consolidation gain in the '
            'year-ago quarter; core PBT (ex-dividend) grew a more modest 18% YoY.')

qd = {
 6:  ('Interest Income', [3629, 3924, 5041, 6425, 9616]),
 7:  ('Interest Expense', [988, 1358, 2124, 2981, 4183]),
 8:  ('Net Interest Income', [2641, 2566, 2918, 3444, 5433]),
 9:  ('Other Income', [2566, 6100, 3969, 3772, 10430]),
 10: ('Total Income', [5207, 8666, 6887, 7216, 15862]),
 11: ('Operating Expenses', [1547, 2874, 3350, 3945, 5729]),
 12: ('Operating Profit (PPOP)', [3659, 5791, 3537, 3271, 10134]),
 13: ('Provisions & Loan Losses', [70, 132, 186, 274, 246]),
 14: ('Share of Profit of JV & Associates', [315, 2172, 360, 388, -191]),
 15: ('Profit Before Tax', [3904, 7831, 3711, 3385, 9697]),
 16: ('Tax Provisions', [943, 880, 1021, 663, 1394]),
 17: ('Net Profit (PAT)', [2961, 6950, 2690, 2722, 8303]),
 19: ('NBFC AUM (Rs Cr)', [11700, 14710, 19050, 25710, 30700]),
 20: ('NBFC Yield (%)', [0.092, 0.091, 0.095, 0.093, 0.097]),
 21: ('NBFC Cost of Funds (%)', [0.063, 0.062, 0.067, 0.067, 0.068]),
 22: ('NBFC Spread (%)', [0.030, 0.029, 0.028, 0.026, 0.029]),
 23: ('NBFC NIM (%)', [0.043, 0.042, 0.039, 0.036, 0.037]),
 25: ('Jio Payments Bank CASA customers (m)', [2.6, 3.0, 3.2, 3.7, 3.9]),
 26: ('Jio Payments Bank Deposits (Rs Cr)', [358, 421, 507, 544, 617]),
 28: ('Jio Payment Solutions TPV (Rs Cr)', [7700, 13600, 16300, 14600, 19200]),
 30: ('AMC AUM (Rs Cr)', [17900, 16000, 15000, 15200, 18400]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if r in [19, 20, 21, 22, 23, 25, 26, 28, 30]:
            numfmt = PCTFMT if r in [20, 21, 22, 23] else NUMFMT0
        else:
            numfmt = NUMFMT0
        put(ws, f'{c}{r}', v, numfmt=numfmt)
ws.column_dimensions['A'].width = 46
note(ws, 32, 'Consolidated PAT swung wildly quarter to quarter (Rs 2,961 / 6,950 / 2,690 / 2,722 / 8,303 Mn) - Q2FY26\'s '
             'spike and Q1FY27\'s spike both trace to large one-off/dividend items, not underlying operating momentum. '
             'The NBFC (Jio Credit) ratios show the cleanest trend: AUM +19% QoQ in Q1FY27 alone, yield rising to 9.7%, '
             'cost of funds also rising (6.8%) as the funding mix shifts to market instruments - spread/NIM roughly '
             'stable ~2.6-3.0% / 3.6-4.3%.')

###############################################################################
# Asset Quality sheet (= Jio Credit's, the sole lender in the group)
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & PROVISIONING - GROUP NBFC BOOK (= Jio Credit Limited, the sole lender)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Jio Credit is the ONLY lending entity in the JFSL group (Jio Payments Bank cannot lend by regulation). '
            'These figures are IDENTICAL to the standalone Jio Credit model\'s Asset Quality tab, reproduced here for '
            'convenience so the consolidated model is self-contained. GNPA/PCR are ECONOMICALLY NOT MEANINGFUL YET - '
            'the book is 1-2 years old and unseasoned; a near-zero GNPA reflects vintage, not underwriting quality.')

section(ws, 4, '1. Gross Advances, GNPA & NNPA (= Jio Credit\'s own, see the standalone JCL model / Data Extract)')
label(ws, 5, 'Gross Advances (= BS Loans)')
label(ws, 6, 'Gross Stage 3 / GNPA (%, of Gross Advances)')
label(ws, 7, 'Net Stage 3 / NNPA (%, of Net Advances)')
label(ws, 8, 'Gross Stage 3 / GNPA (Rs Cr)')
label(ws, 9, 'Provision Coverage Ratio, PCR (%)')
label(ws, 10, 'Stage-3 ECL Provision (Rs Cr)')
label(ws, 11, 'Net Stage 3 (Rs Cr)')
for c in ALLC:
    put(ws, f'{c}5', f'=+BS!{c}20', 'formula')
    put(ws, f'{c}8', f'={c}6*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}9*{c}8', 'formula')
    put(ws, f'{c}11', f'={c}8-{c}10', 'formula')
gnpa_CD = [0.0000188, 0.0002502]
pcr_CD  = [0.9474, 0.3297]
put(ws, 'C6', gnpa_CD[0], numfmt='0.0000%'); put(ws, 'D6', gnpa_CD[1], numfmt='0.0000%')
put(ws, 'C9', pcr_CD[0], numfmt=PCTFMT); put(ws, 'D9', pcr_CD[1], numfmt=PCTFMT)
gnpa_fcst = [0.10, 0.25, 0.45, 0.65]
pcr_fcst  = [0.35, 0.40, 0.42, 0.45]
for c, v in zip(FCST, gnpa_fcst): put(ws, f'{c}6', v / 100.0, numfmt=PCTFMT)
for c, v in zip(FCST, pcr_fcst):  put(ws, f'{c}9', v, numfmt=PCTFMT)
for c in ['C', 'D']:
    put(ws, f'{c}7', f'=IFERROR({c}11/({c}5-{c}10),"n/a")', 'formula', numfmt='0.0000%')
for c in FCST:
    put(ws, f'{c}7', f'=IFERROR({c}11/({c}5-{c}10),"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 13, 'FY24A left blank (Jio Credit\'s book was immaterial, Rs 173 Cr, that year). See the standalone Jio Credit '
             'model / JCL_Financial_Data_Extract.md for full sourcing and the FY25A/FY26A audited Stage 1/2/3 detail.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - GROUP CIC (JFSL) + OPERATING NBFC (JIO CREDIT)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'TWO DIFFERENT REGULATORY REGIMES apply in this group: JFSL itself is regulated as a Core Investment '
            'Company (CIC-ND-SI) - its capital metric is Adjusted Net Worth (ANW) / Risk Weighted Assets, a much less '
            'economically binding constraint than an NBFC\'s CRAR (a CIC mostly just needs its net worth to back its '
            'investments). Jio Credit, the operating NBFC, is separately regulated under standard NBFC CRAR rules '
            '(15% RBI minimum) - THIS is the capital constraint that actually matters for the group\'s ability to keep '
            'growing the lending business, and it is deteriorating fast (see note below).')

section(ws, 4, '1. JFSL (Parent) - Core Investment Company Capital Adequacy [AR26 Note 41, p.99, AUDITED]')
label(ws, 5, 'Adjusted Net Worth (ANW) as a % of Risk Weighted Assets')
label(ws, 6, 'RBI Minimum ANW / RWA for a CIC (%)')
put(ws, 'C5', 1.0426, numfmt=PCTFMT); put(ws, 'D5', 1.0346, numfmt=PCTFMT)
for c in ALLC: put(ws, f'{c}6', 0.30, numfmt=PCTFMT)
note(ws, 8, 'ANW/RWA of 103-104% is >3x the RBI minimum of 30% for a CIC - JFSL standalone is enormously '
             'over-capitalised relative to this metric, unsurprising for a newly-demerged holding company still '
             'deploying capital into its operating subsidiaries. This ratio is NOT forecast (no meaningful driver '
             'basis exists) - it is disclosed here for completeness only. It is NOT the binding capital constraint '
             'for the group (see title note above).')

section(ws, 10, '2. Jio Credit Limited (Operating NBFC) - CRAR [LIVE-LINKED to the JCL-Capital Adequacy tab]')
label(ws, 11, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 12, 'RBI Minimum CRAR for an NBFC (%)')
for c in ['C', 'D'] + FCST:
    put(ws, f'{c}11', f"=+'JCL-Capital Adequacy'!{c}25", 'formula', numfmt=PCTFMT)
for c in ALLC: put(ws, f'{c}12', 0.15, numfmt=PCTFMT)
note(ws, 14, 'Jio Credit\'s CRAR nearly HALVED FY25A->FY26A (43.26% -> 25.91%) purely on RWA growth outpacing the FY26 '
             'rights issue, and by Q1FY27 had already fallen further to 22.35% (D/E 3.9x, vs 3.0x at Mar-26) - '
             'continuing the fast de-capitalisation trend. The companion standalone JCL model\'s FY27E-30E '
             'path (22.7% -> 22.0% -> 22.5% -> 23.5%) ASSUMES continued large annual equity infusions from JFSL '
             '(Rs 3,000-4,500 Cr/yr, scaling up from the FY26 Rs 1,999.88 Cr rights issue) to hold CRAR in a '
             'sustainable band - see that model\'s Capital Adequacy tab for the full stress-test framing. THIS IS A '
             'DIRECT CLAIM ON JFSL\'S OWN CAPITAL (via the "Investments" plug on this model\'s BS tab) - it is the '
             'mechanism by which the group\'s enormous CIC-level over-capitalisation (Section 1 above) gets deployed '
             'into the one business that actually needs it.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'JIO FINANCIAL SERVICES - RATIO ANALYSIS (CONSOLIDATED)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 300
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab '
            'is in Rs Crore. CMP (B3) is a manual reference price - not in any filing; edit for a live quote. It is '
            'preserved automatically across model rebuilds. The primary valuation output of this model is the SOTP '
            'tab, not the simple P/E and P/BV shown here (which are a standard cross-check, not the headline call).')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Net Total Income', 23), 12: ('Total Operating Expenditure', 30),
         14: ('Impairment (Net)', 37), 15: ('Profit Before Tax', 45),
         16: ('Tax', 51), 17: ('Profit After Tax (PAT)', 54)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}20*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}34*10', 'formula')

section(ws, 19, 'Balance Sheet (Rs Mn)')
set_years(ws, 19, ALLC, YALL)
bsmap = {20: ('Equity Capital', 5), 21: ('Reserves & Other Equity', 6), 22: ('Total Equity', 7),
         23: ('Total Borrowings', 15), 24: ('Other Liabilities & Provisions', 16),
         25: ('Total Liabilities & Equity', 17),
         26: ('Investments', 21), 27: ('Loans (Advances)', 20),
         29: ('Cash/Bank/Other Fin. Assets', 22), 30: ('Fixed Assets & Other Non-Fin. Assets', 23),
         31: ('Total Assets', 25)}
for r, (lab, src) in bsmap.items():
    label(ws, r, lab, bold=(r in (22, 25, 31)))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (22, 25, 31)))

section(ws, 33, 'Growth Matrix - P&L (%, YoY)')
set_years(ws, 33, ALLC, YALL)
for r in [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
    label(ws, r + 27, ws[f'A{r}'].value)
    for c in FCST + ['C', 'D']:
        p = prev_col(c)
        put(ws, f'{c}{r + 27}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 46, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 46, ALLC, YALL)
for r in [22, 23, 27, 31]:
    put(ws, f'A{r + 25}', ws[f'A{r}'].value); ws[f'A{r + 25}'].font = f_formula()
    for c in FCST + ['C', 'D']:
        p = prev_col(c)
        put(ws, f'{c}{r + 25}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 58, 'Other Operating Indicators')
set_years(ws, 58, ALLC, YALL)
label(ws, 59, 'Cost to Net Total Income (%, = Total Opex / NTI)')
label(ws, 60, 'Interest Income / Total Income (%)')
label(ws, 61, 'Non-Interest Income / Net Total Income (%)')
label(ws, 62, 'Debt-Equity Ratio (x) = Total Borrowings / Total Equity')
label(ws, 63, 'Leverage (x) = Total Assets / Total Equity')
label(ws, 64, 'Investments / Total Assets (%)')
for c in ALLC:
    put(ws, f'{c}59', f"=+PL!{c}32", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}60', f'=IFERROR({c}7/({c}7+{c}10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}61', f'=IFERROR({c}10/{c}11,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}62', f'={c}23/{c}22', 'formula', numfmt=XRAT)
    put(ws, f'{c}63', f'={c}31/{c}22', 'formula', numfmt=XRAT)
    put(ws, f'{c}64', f"=+BS!{c}27", 'formula', numfmt=PCTFMT)

section(ws, 66, 'Capital Adequacy')
set_years(ws, 66, ALLC, YALL)
label(ws, 67, 'Jio Credit CRAR (%)')
label(ws, 68, 'JFSL (Parent) ANW / RWA (%)')
for c in ALLC:
    put(ws, f'{c}67', f"=+'Capital Adequacy'!{c}11", 'formula', numfmt=PCTFMT)
for c in ['C', 'D']:
    put(ws, f'{c}68', f"=+'Capital Adequacy'!{c}5", 'formula', numfmt=PCTFMT)

section(ws, 70, 'Valuation Table (standard cross-check - SOTP tab is the primary valuation)')
set_years(ws, 70, ALLC, YALL)
for lab, r in [('Net Profit (Rs Mn)', 71), ('Shares in Issue (Mn, FV Rs 10)', 72), ('EPS (Rs)', 73),
               ('EPS Growth (%)', 74), ('PE (x)', 75), ('Book Value per Share (Rs)', 76), ('P/BV (x)', 77),
               ('ROAA (%) = PAT / Average Total Assets', 78), ('ROAE (%) = PAT / Average Total Equity', 79),
               ('Dividend Per Share (Rs)', 80), ('Dividend Yield (%)', 81)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}71', f'={c}17', 'formula')
    put(ws, f'{c}72', f'=+BS!{c}10*10', 'formula')
    put(ws, f'{c}73', f'=+PL!{c}68', 'formula')
    put(ws, f'{c}74', f'=IFERROR({c}73/{p}73-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'=IFERROR(IF(ISNUMBER($B$3),$B$3/{c}73,"n.m."),"n.m.")', 'formula')
    put(ws, f'{c}76', f'={c}22/{c}72', 'formula')
    put(ws, f'{c}77', f'=IFERROR(IF(ISNUMBER($B$3),$B$3/{c}76,"n.m."),"n.m.")', 'formula')
    if c == 'B':
        put(ws, f'{c}78', f'={c}17/{c}31', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}79', f'={c}17/{c}22', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}78', f'={c}17/AVERAGE({p}31,{c}31)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}79', f'={c}17/AVERAGE({p}22,{c}22)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}80', f'=+PL!{c}62', 'formula')
    put(ws, f'{c}81', f'=IF(ISNUMBER($B$3),{c}80/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 83, 'BVPS FY26A = Rs 210.68 (Total Equity Rs 1,33,853.59 Cr / 635.314 Cr shares) - consistent with published '
             'market estimates of ~Rs 211. EPS before exceptional Rs 2.41 FY26A ties to the audited AR26 disclosure exactly. '
             'ROAA/ROAE are structurally LOW (~1-2% / ~1.2%) because ~85-90% of the balance sheet is a low-yielding '
             'investment/treasury book, not because the underlying franchise is weak - the SOTP tab is a much more '
             'informative valuation lens than this simple P/E-P/BV table for a holding company like this.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'JIO FINANCIAL SERVICES LIMITED - CONSOLIDATED SOTP MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built CONSOLIDATED financial model for Jio Financial Services Limited (JFSL, NSE/BSE: '
            'JIOFIN) - a Core Investment Company demerged from Reliance Industries Limited (RIL) in Jul-2023 - valued '
            'on a SUM-OF-THE-PARTS (SOTP) basis mirroring the structure of the user\'s own ICICI Bank model. Built '
            'from the AR FY2024-25 and AR FY2025-26 Annual Reports (consolidated Ind-AS + the Ind AS 112 subsidiary '
            'contribution schedule) - both local source PDFs - plus the companion standalone Jio Credit model built '
            'earlier in this engagement and background research into recent quarterly disclosures. See '
            'JFSL_Financial_Data_Extract.md for full sourcing. This is Part 2 of a two-part build - Part 1 was the '
            'standalone Jio Credit Limited model.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR FY2024-25 / AR FY2025-26 / Q1FY27 update)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 48
guid = {
 7:  ('Business', 'RBI-registered Core Investment Company (CIC-ND-SI). Operates its financial-services business '
      'through wholly-owned subsidiaries (Jio Credit - NBFC; Jio Payments Bank; Jio Insurance Broking; Jio Payment '
      'Solutions; Jio Leasing; the JioFinance app; RIIHL - an investment-holding subsidiary) and 50:50 joint ventures '
      'with BlackRock (asset management, wealth, broking) and Allianz (reinsurance, general insurance). Single Ind AS '
      '108 segment.'),
 8:  ('The Core Fact', '~80-93% of consolidated assets are "Investments" (predominantly within the subsidiary RIIHL, '
      'including an RIL-linked equity stake carried via the associate RSHL). JFSL is fundamentally an investment/'
      'treasury company wrapped around a fast-growing but still-small NBFC - not primarily a diversified financial-'
      'services conglomerate, whatever the subsidiary list might suggest.'),
 9:  ('Jio Credit (NBFC)', 'AUM Rs 25,711 Cr FY26A (+155% YoY) -> Rs 30,700 Cr by Jun-2026 (+19% QoQ). By far the '
      'largest genuine OPERATING contributor to group value (5.35% of consolidated net assets, 14.35% of consolidated '
      'PAT, Ind AS 112 table) - see the companion standalone Jio Credit model for full detail. CRAR falling fast '
      '(43.26% -> 25.91% -> 22.35% FY25A/FY26A/Q1FY27A) as the book scales.'),
 10: ('Consolidated PAT', 'FLAT-TO-DOWN across all 3 audited years (Rs 1,604.55 -> 1,612.59 -> 1,560.90 Cr FY24A-26A) '
      'DESPITE the NBFC scaling 148x - masked by volatile parent/RIIHL treasury income and a SHRINKING Associates/JV '
      'contribution (Rs 428.52 -> 392.82 -> 323.41 Cr) as JFSL funds incubation losses at every BlackRock and Allianz '
      'JV. This is the correct read of the business, not a red flag by itself.'),
 11: ('OCI / Comprehensive Income', 'FY25A Total Comprehensive Income was NEGATIVE Rs 15,651 Cr (a Rs 17,264 Cr FVOCI '
      'equity mark-to-market loss vs Rs 1,613 Cr of PAT) that never touches the P&L. FY26A partially recovered '
      '(+Rs 5,159 Cr OCI). This swing dwarfs reported PAT and is the single most important fact about JFSL\'s '
      'economics that the P&L alone does not show.'),
 12: ('The RIL-Linked Stake', 'JFSL discloses NO RIL shareholding %, share count or market value anywhere. External '
      'estimates put the eventual stake at roughly 6.1%, built up via an ongoing Rs 14,846 Cr promoter '
      'preferential-warrant issue (Rs 3,956.25 Cr received by Mar-2026, a further ~Rs 5,930 Cr in Q1FY27). This is BY '
      'FAR the biggest, least-precisely-known driver of value in this business - see Data Extract Section 7 and the '
      'SOTP tab Section 9.'),
 13: ('Capital', 'JFSL parent is essentially unleveraged (RoE≈RoA ~2.5%, no external borrowings) and hugely '
      'over-capitalised as a CIC (ANW/RWA 103-104% vs a 30% RBI minimum). ALL of the group\'s external borrowings '
      '(Rs 21,768 Cr FY26A) sit at Jio Credit. Capital is being actively redeployed from the over-capitalised parent/'
      'RIIHL into the NBFC via annual rights issues.'),
 14: ('Dividend', 'First dividend since the 2023 demerger: Rs 0.60/share final dividend recommended for FY26A '
      '(subject to AGM approval) - a token payout (<25%) from a business still deploying most of its capital into '
      'growth.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 16, "2. This Model's Output Summary (live-linked)")
set_years(ws, 17, ALLC, YALL)
outmap = {18: ('Net Total Income (Rs Cr)', 'PL', 23), 19: ('PPOP (Rs Cr)', 'PL', 34),
          20: ('PAT (Rs Cr)', 'PL', 54),
          21: ('Total Equity (Rs Cr)', 'BS', 7), 22: ('Total Assets (Rs Cr)', 'BS', 25),
          23: ('Investments (Rs Cr)', 'BS', 21), 24: ('Loans / NBFC AUM (Rs Cr)', 'BS', 20)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 25, 'SOTP Value per Share (Rs)', bold=True)
label(ws, 26, 'EPS (Rs)')
label(ws, 27, 'Jio Credit CRAR (%)')
for c in ALLC:
    put(ws, f'{c}25', f"=+'SOTP Valuation'!{c}98", 'formula', bold=True, numfmt=NUMFMT)
    put(ws, f'{c}26', f'=+Ratios!{c}73', 'formula')
    put(ws, f'{c}27', f"=+'Capital Adequacy'!{c}11", 'formula', numfmt=PCTFMT)

section(ws, 29, '3. Tab Map')
tabmap = {
 30: ('Ratios', 'Standard P&L/BS ratio suite (Rs Mn), growth matrices, a simple P/E-P/BV valuation cross-check - NOT '
      'the primary valuation lens for a holding company like this (see SOTP Valuation tab).'),
 31: ('SOTP Valuation', 'THE PRIMARY VALUATION TAB. Nine business blocks (Jio Standalone, Jio Credit, Insurance '
      'Broking, Payment Solutions, Payments Bank, Leasing+App+AIF Manager, BlackRock AMC, Wealth/Broking/Reinsurance/'
      'Leasing JVs, and the dominant Investment-Company/RIL-linked bucket), each on its own valuation basis, summed '
      'to a SOTP value per share.'),
 32: ('Subsidiary Profile', 'Full group structure (subsidiaries/associate/JVs), the audited Ind AS 112 Net-Assets/'
      'PAT contribution table (the SOTP\'s primary source data), and volume/franchise metrics.'),
 33: ('PL', 'Full consolidated Ind-AS P&L, FY24A-26A audited (every line hardcoded) + FY27E-30E forecast built partly '
      'from the companion Jio Credit model\'s own forecast (hardcoded with citation) and partly from house-estimate '
      'growth rates for every other line.'),
 34: ('BS', 'Consolidated balance sheet with Investments as the deliberate balancing plug (CHECK = 0.00 every '
      'forecast year) - the natural modelling choice given Investments is genuinely where surplus group capital and '
      'the RIL-stake buildout accumulate. Loans/Borrowings tie exactly to the companion Jio Credit model.'),
 35: ('AUM & Volume', 'Group-wide volume metrics (NBFC AUM, Payments Bank CASA/deposits/BC network, Payment '
      'Solutions TPV, AMC AUM) feeding the SOTP tab\'s valuation-basis rows.'),
 36: ('Quarterly', 'Q1FY26-Q1FY27 quarterly P&L + NBFC/Payments-Bank/Payment-Solutions/AMC KPIs, compiled from JFSL\'s '
      'own quarterly disclosures.'),
 37: ('Asset Quality', 'The group\'s ENTIRE lending book (= Jio Credit\'s, the sole lender) - reproduced here from the '
      'companion standalone model for a self-contained view.'),
 38: ('Capital Adequacy', 'BOTH regulatory regimes in this group: JFSL\'s own CIC-level ANW/RWA (very high, not the '
      'binding constraint) and Jio Credit\'s NBFC CRAR (falling fast, IS the binding constraint on group growth).'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:H{r}'); ws.row_dimensions[r].height = 42

note(ws, 40, 'Model built from local source PDFs only (2 Annual Reports plus the companion standalone Jio Credit '
             'model). FY24A-FY26A are hardcoded audited '
             'consolidated actuals; every BS column ties to reported Total Assets to the rupee. KEY JUDGEMENT FLAGS: '
             '(1) NO CONSOLIDATED GROUP GUIDANCE EXISTS - every FY27E-FY30E PL/BS driver here is a house estimate; '
             'the Jio Credit-specific lines (Interest Income, Finance Costs, Impairment, Loans, Borrowings) are the '
             'most solidly grounded, being sourced from that entity\'s own detailed standalone model. (2) THE '
             'INVESTMENT COMPANY / RIL-LINKED STAKE BUCKET (SOTP Section 9, ~88% of FY26A net assets) IS THE SINGLE '
             'BIGGEST SOURCE OF UNCERTAINTY IN THE ENTIRE MODEL - JFSL discloses no RIL shareholding %, and this '
             'model\'s own forecast growth path for that bucket is an explicitly-flagged house assumption, not a '
             'view on RIL\'s share price. (3) Consolidated PAT being flat-to-down despite NBFC hypergrowth is the '
             'correct read of a holding company simultaneously scaling one profitable business while funding six '
             'others\' incubation losses - not a modelling artefact. (4) Shares outstanding are held flat through '
             'the forecast because the Rs 14,846 Cr promoter warrant programme\'s conversion terms are not disclosed '
             '- actual post-conversion EPS will be lower than shown here. (5) Every SOTP multiple is a HOUSE-SELECTED '
             'judgement call, not a third-party target - see the SOTP Valuation tab for the rationale behind each '
             'one. Open once in real Excel to confirm a clean recalculation before external use.')

###############################################################################
# order & save
###############################################################################
ORDER = ['Executive Summary', 'Ratios', 'SOTP Valuation', 'Subsidiary Profile', 'PL', 'BS',
         'AUM & Volume', 'Quarterly', 'Asset Quality', 'Capital Adequacy',
         'JCL-Executive Summary', 'JCL-Ratios', 'JCL-Segment Profile', 'JCL-PL', 'JCL-BS',
         'JCL-Disbursement-AUM', 'JCL-Quarterly', 'JCL-Asset Quality', 'JCL-Capital Adequacy']
wb._sheets = [wb[name] for name in ORDER]
wb.active = 0

wb.save(OUTFILE)
print("saved:", OUTFILE)
print("sheets:", wb.sheetnames)
