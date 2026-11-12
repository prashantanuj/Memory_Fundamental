# -*- coding: utf-8 -*-
"""
Builds "Five-Star Business Finance - Financial Model.xlsx"

Mirrors the structure / mechanics of the companion Northern Arc, Manappuram, Sundaram
Finance, Muthoot Finance, Bajaj Finance, Cholamandalam, PNB Housing Finance, India
Shelter, Aadhar Housing, Aptus and Aavas models (9 tabs: Executive Summary, Ratios,
Segment Profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy),
adapted to Five-Star Business Finance Ltd's actual STANDALONE disclosure set - a
non-deposit-taking NBFC-ICC (RBI Reg. B-07.00286) lending small secured business /
micro-LAP loans (ATS ~Rs 3-5 lakh) to self-employed, informal-income customers against
self-occupied residential property; southern-India concentrated (AP ~36% / TN ~28% /
TG ~19% of gross loans FY26). Founder-promoter D Lakshmipathy (Chairman & MD); promoter
group ~18.4%. Listed Nov-2022. FV Re 1 (no split / bonus in window).

Real data: FIVESTAR_Financial_Data_Extract.md (this folder), sourced from the FY2022-
FY2026 Annual Reports (standalone Ind-AS statements + RBI disclosure notes), the
Q1FY26-Q1FY27 investor PPTs and the Q1FY27 earnings-call transcript / summary - all
local source PDFs.

Five-Star reports natively in Rs LAKHS; every hardcode below is restated to Rs Crore
(= lakhs / 100). All tabs are Rs Crore EXCEPT 'Ratios' which is Rs Million (= Cr x 10).
STANDALONE is the SOLE modelling basis - Five-Star has NO subsidiary / associate / JV,
so Ind AS 110 does not apply and standalone == the whole entity.

FY23A-FY26A audited standalone actuals (hardcoded) + FY27E-FY30E forecast (driven);
FY22A opening balances also hardcoded for the FY23A averages. The script rebuilds the
ENTIRE workbook from scratch on every run; a live CMP typed into Ratios!B3 is read
back and carried forward automatically.

KEY COMPANY-SPECIFIC POINTS (see the data-extract .md for full sourcing):
 * Reports in Rs LAKHS -> /100.  FV Re 1, no split/bonus, no equity raise since the
   Nov-2022 IPO (only ESOP exercise - equity share capital creeps 29.13 -> 29.52 Cr).
 * MAIDEN DIVIDEND: Rs 2.00/sh (200% of Re 1 FV) declared for FY25A and FY26A; NIL for
   FY22A-FY24A.  FY26 payout ~5.4%.  Modelled DPS Rs 2.50 -> 4.00 (payout stays ~6-9%).
 * NO exceptional items any year.  Single Ind AS 108 segment (business + small housing
   loans, one CODM view).  NO deposits, NO subordinated / perpetual debt EVER
   (Tier II = 0 every year).  Debt securities = plain NCD; Borrowings-other = bank TL +
   ECB + securitisation.
 * FY26 CREDIT-COST SPIKE is the whole story: impairment Rs 216.3 Cr (FY25 Rs 89.0 Cr),
   GNPA 1.79% -> 3.37%, PAT essentially FLAT YoY (+2%) despite +11% AUM - micro-LAP
   stress after the ~200 bps Oct-2024 lending-rate cut + MFI-sector customer-overlap
   deleveraging.  Q1FY27 already improving (1+DPD -60 bps, 30+ -31 bps QoQ).
 * PCR (Stage-3 ECL / Stage-3 gross) STRUCTURALLY sub-55% (41.4% FY26A) - 100%
   mortgage-secured at low LTV.  Do NOT "fix" (same logic as India Shelter / Aptus).
 * Capital adequacy FULLY DISCLOSED in every AR (Tier I, RWA, CRAR absolutes) - the tab
   uses the disclosed figures, it does NOT derive them.  CRAR ~50-52% = >3x the RBI 15%
   minimum -> a very large re-levering runway.
 * CENTRAL FORECAST CALL: management guides Gross D/E from 1.11x (FY26A) toward ~2.0x
   over 6-8 quarters - the model re-levers borrowings/net-advances 0.63x -> ~1.00x, which
   holds RoE ~15% (offsetting spread compression + a still-elevated credit cost) while CRAR normalises from ~52% toward the
   mid-30s%; RoAA eases as leverage builds (management flagged this trade-off).  A
   slower D/E glide keeps RoE ~14-15% and CRAR >40%.
 * FY27 guidance: AUM growth ~20%; credit cost 1.7-1.9% of AUM (trending lower), GNPA
   <3%; yield contraction "largely done", settling ~22% contractual, spreads flat;
   opex/assets 5.75-6.0% FY27 then operating leverage from FY28 (steady-state 5.25-5.5%);
   ~50-60 branch adds/yr; new product launch in 3-6 months.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Five-Star Business Finance - Financial Model.xlsx"

EXISTING_CMP = None
try:
    _prev = openpyxl.load_workbook(OUTFILE, data_only=False)
    if 'Ratios' in _prev.sheetnames:
        _v = _prev['Ratios']['B3'].value
        if isinstance(_v, (int, float)):
            EXISTING_CMP = _v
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

HIST = ['B', 'C', 'D', 'E']              # FY23A FY24A FY25A FY26A
FCST = ['F', 'G', 'H', 'I']              # FY27E..FY30E
ALLC = HIST + FCST
YH = ['FY23A', 'FY24A', 'FY25A', 'FY26A']
YF = ['FY27E', 'FY28E', 'FY29E', 'FY30E']
YALL = YH + YF

def prev_col(c):
    i = ALLC.index(c)
    return c if i == 0 else ALLC[i - 1]

# FY22A opening constants (Rs Cr) used for FY23A averages / roll-forwards
FY22_LOAN   = 5102.41
FY22_DS     = 1008.53                     # Debt securities (NCD)
FY22_BO     = 1550.30                     # Borrowings-other (bank TL + ECB + securitisation)
FY22_BORTOT = FY22_DS + FY22_BO           # = 2558.83
FY22_TA     = 6343.07
FY22_NW     = 3710.35

###############################################################################
# PL sheet
###############################################################################
ws = new_sheet('PL')
set_title(ws, 'PROFIT & LOSS ACCOUNT - STANDALONE, IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, restated from Rs Lakhs to Rs Crore (Five-Star reports in Lakhs). FY25A/FY26A from '
            'AR2026 p136; FY23A/FY24A from AR2024 p124; FY22A (for averages) from AR2023 p115. Every revenue / expense LINE '
            'ITEM is a hardcoded audited figure; NII, NTI, PPOP, PBT, tax and PAT are computed and cross-checked against the '
            'reported subtotals (memo rows) - the tie is exact bar <=0.02 Cr of 2-dp restatement rounding. NO exceptional '
            'items in any year, NO subsidiary (standalone == the whole entity). Model PPOP (row 34) ties EXACTLY to the '
            'company investor-deck PPOP (memo row 35; deck Rs 16,791 Mn FY26A). The company deck grosses interest income and '
            'books write-off recoveries in "other income" - that presentation is on the Quarterly tab, not here. '
            'FY27E-FY30E computes every subtotal live.')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income (loans + bank deposits + G-sec, amortised cost)')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fees & Commission Income')
label(ws, 14, 'Fees & Commission Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Net Gain on Fair Value Changes (treasury / G-sec MTM)')
label(ws, 16, 'Other Income (penal charges recoveries, bad-debt recoveries, misc.)')
label(ws, 17, 'Other Income (%, of PRIOR-period Total Assets) - drives row 16')
label(ws, 20, 'Total Non-Interest & Other Income', bold=True)
label(ws, 21, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 23, 'Net Total Income (NTI = NII + Non-Interest & Other Income)', bold=True)
label(ws, 24, 'Net Total Income Growth (%, YoY)')

section(ws, 26, '3. Operating Expenses')
label(ws, 27, 'Employee Benefits Expense')
label(ws, 28, 'Depreciation, Amortisation & ROU Depreciation')
label(ws, 29, 'Other Expenses')
label(ws, 30, 'Total Operating Expenditure', bold=True)
label(ws, 31, 'Operating Expenditure Growth (%, YoY)')
label(ws, 32, 'Cost to Net Total Income (%) = Opex / NTI')

label(ws, 34, 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', bold=True)
label(ws, 35, 'Memo: PPOP as presented in company investor deck')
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
label(ws, 60, 'Dividend Per Share (Rs, FV Re 1)')
label(ws, 61, 'Equity Dividend for the Year (Rs Cr, = DPS x period-end shares)')
label(ws, 62, 'Payout Ratio (%, of PAT)')

section(ws, 64, 'Per-Share Data (linked from BS)')
label(ws, 65, 'Period-end Shares Outstanding (Cr, FV Re 1)')
label(ws, 66, 'EPS (Rs) - reported basic (FY23A-26A) / PAT / period-end shares (FY27E+)', bold=True)
label(ws, 67, 'EPS as reported - basic (Rs)')
label(ws, 68, 'Memo: EPS = PAT / period-end shares (all years)')

# ---- historical actuals (Rs Cr, audited standalone; B..E = FY23A..FY26A) ----
hist_ii    = [1498.78, 2116.58, 2766.28, 3129.12]
hist_fc    = [266.25, 468.50, 667.98, 737.19]
hist_fee   = [13.76, 21.92, 32.17, 46.55]
hist_fvtpl = [8.31, 44.34, 49.40, 42.45]
hist_oi    = [8.08, 12.25, 18.18, 27.85]
hist_emp   = [346.43, 428.59, 521.10, 629.89]
hist_dep   = [17.31, 24.57, 30.38, 37.05]
hist_oe    = [74.06, 102.14, 127.00, 162.72]
hist_ppop_deck = [824.8, 1171.3, 1519.6, 1679.1]   # deck PPOP = reported PBT + loan losses & provisions (10-yr snapshot, Rs mn /10)
hist_imp   = [20.15, 55.36, 88.97, 216.32]
hist_ct    = [207.15, 298.83, 371.61, 365.04]
hist_dt    = [-5.92, -18.81, -13.50, -0.97]
hist_pbt_rep = [804.73, 1115.94, 1430.59, 1462.82]
hist_pat   = [603.50, 835.92, 1072.49, 1098.75]
hist_oci   = [-2.21, -1.77, -2.90, 7.75]
hist_dps   = [0.0, 0.0, 2.00, 2.00]
hist_eps_rep = [20.71, 28.64, 36.61, 37.31]
for c, v in zip(HIST, hist_ii):    put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):    put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):   put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fvtpl): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_oi):    put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_emp):   put(ws, f'{c}27', v)
for c, v in zip(HIST, hist_dep):   put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_oe):    put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_ppop_deck): put(ws, f'{c}35', v, 'formula')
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
    put(ws, f'{c}20', f'={c}13+{c}15+{c}16', 'formula', bold=True)
    put(ws, f'{c}23', f'={c}9+{c}20', 'formula', bold=True)
    put(ws, f'{c}30', f'={c}27+{c}28+{c}29', 'formula', bold=True)
    put(ws, f'{c}32', f'=IFERROR({c}30/{c}23,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'={c}23-{c}30', 'formula', bold=True)
    put(ws, f'{c}40', f"=IFERROR({c}38/AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5),\"n/m\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}42', f'={c}34-{c}38', 'formula', bold=True)
    put(ws, f'{c}48', f'={c}46+{c}47', 'formula', bold=True)
    put(ws, f'{c}49', f'=IFERROR({c}48/{c}42,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}51', f'={c}42-{c}48', 'formula', bold=True)
    put(ws, f'{c}57', f'={c}51+{c}56', 'formula', bold=True)
    put(ws, f'{c}61', f'={c}60*BS!{c}10', 'formula')
    put(ws, f'{c}62', f'=IFERROR({c}61/{c}51,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}65', f'=+BS!{c}10', 'formula')
    put(ws, f'{c}68', f'={c}51/{c}65', 'formula')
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

for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}17', f'=IFERROR({c}16/BS!{p}25,"n/a")', 'formula', numfmt=PCTFMT)

for c in HIST:
    put(ws, f'{c}66', f'=+{c}67', 'formula', bold=True)
for c in FCST:
    put(ws, f'{c}66', f'={c}51/{c}65', 'formula', bold=True)

note(ws, 70, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven by '
             'the Segment Profile tab\'s blended-yield build and two-instrument cost-of-funds build (Sections 2 & 3 there), '
             'calibrated so model = audited to ~100% for FY23A-FY26A. Fee income grows off row 73. FVTPL gain held flat in '
             'absolute (small, volatile G-sec / treasury MTM line). Other income ~0.15-0.20% of prior assets. Opex is driven '
             'off a target Cost-to-NTI ratio (mgmt: opex/assets 5.75-6.0% FY27 then operating leverage from FY28). Credit '
             'cost (row 38) is driven off Asset Quality at the guided rate (1.7-1.9% of AUM FY27, normalising after). '
             'Effective tax ~25.0% (statutory 25.17%; small s.80JJAA deduction). DPS Rs 2.50 -> 4.00 (maiden dividend was '
             'FY25A; payout stays a modest ~6-9%).')

section(ws, 72, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 73, 'Fees & Commission Income Growth (%, YoY)')
label(ws, 74, 'Net Gain on Fair Value Changes (Rs Cr, absolute)')
label(ws, 75, 'Other Income (%, of PRIOR-period Total Assets)')
label(ws, 76, 'Target Cost to Net Total Income (%) - drives Total Operating Expenditure')
label(ws, 77, 'Credit Cost (%, of Average Gross Advances)')
label(ws, 78, 'Effective Tax Rate (%, of PBT)')
label(ws, 79, 'Dividend Per Share (Rs)')
fee_g    = [0.20, 0.18, 0.16, 0.15]
fv_abs   = [45.00, 45.00, 46.00, 46.00]
oi_r     = [0.0018, 0.0018, 0.0017, 0.0017]
cti_tgt  = [0.3400, 0.3200, 0.3100, 0.3000]
cc_rate  = [0.0180, 0.0150, 0.0130, 0.0120]
tax_rate = [0.2500, 0.2500, 0.2500, 0.2500]
dps_fcst = [2.50, 3.00, 3.50, 4.00]
for c, v in zip(FCST, fee_g):    put(ws, f'{c}73', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_abs):   put(ws, f'{c}74', v, numfmt=NUMFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}75', v, numfmt=PCTFMT)
for c, v in zip(FCST, cti_tgt):  put(ws, f'{c}76', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}77', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, dps_fcst): put(ws, f'{c}79', v, numfmt=NUMFMT)
note(ws, 81, 'FY27E-30E drivers calibrated to Five-Star\'s FY23A-26A ratio history and the Q1FY27 earnings-call guidance '
             '(27-Jul-2026): AUM growth ~20% FY27 ("the 20% loan growth guidance stays"); yield contraction "largely done" '
             '- a further 10-15 bps then settling ~22% contractual (model blended yield on avg NET advances eases 25.4% -> '
             '23.5%); spreads roughly flat (CoF eases ~9.1% -> ~8.5% as the repo-easing cycle transmits). Credit cost 1.80% '
             'FY27E (guidance 1.7-1.9% of AUM, trending lower) normalising to 1.20% FY30E as the FY26 micro-LAP stress '
             'clears. Cost-to-NTI 33.1% FY26A -> 34.0% FY27E (elevated employee comp, no operating leverage) then 32/31/30% '
             'FY28E-30E (operating leverage "from FY28"). Fee income +15-20%/yr. Tax 25.0%. DPS Rs 2.50 -> 4.00.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, restated from Rs Lakhs to Rs Crore. FY25A/FY26A from AR2026 p134; FY23A/FY24A from '
            'AR2024 p122-123; FY22A opening (for FY23A averages) from AR2023 p113. Every historical column ties EXACTLY to '
            'reported Total Assets (Rs 8,702.83 / 11,688.78 / 14,420.56 / 15,789.74 Cr FY23A-26A). FY27E-FY30E: Cash & Bank '
            '(row 24) is the deliberate balancing item - CHECK (row 30) = exactly 0.00 every forecast year. Five-Star is '
            'NON-deposit-taking; funding is Debt Securities (plain NCD) + Borrowings-other (bank term loans + ECB + '
            'securitisation). NO subordinated / perpetual debt EVER, so row 13 = 0 every year; lease liabilities sit inside '
            'Other Liabilities (row 16), not broken out.')

section(ws, 4, 'Liabilities & Equity')
label(ws, 5, 'Equity Share Capital (FV Re 1)')
label(ws, 6, 'Other Equity (Reserves & Surplus incl. securities premium, ESOP reserve)')
label(ws, 7, 'Net Worth (accounting)', bold=True)
label(ws, 9, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV) - drives BVPS/EPS')
label(ws, 10, 'Period-end Shares Outstanding (Cr) [alias for PL link]')
label(ws, 11, 'Debt Securities (Non-Convertible Debentures)')
label(ws, 12, 'Borrowings Other than Debt Securities (bank TL + ECB + securitisation)')
label(ws, 13, 'Subordinated Liabilities (none - Five-Star has never issued sub / perpetual debt)')
label(ws, 14, 'Lease Liabilities (shown inside Other Liabilities row 16; kept 0 here)')
label(ws, 15, 'Total Borrowings', bold=True)
label(ws, 16, 'Other Liabilities & Provisions (trade payables + other fin. liab. incl. leases + provisions + tax + non-fin.)')
label(ws, 17, 'Total Liabilities & Equity', bold=True)
hist_esc = [29.14, 29.24, 29.44, 29.52]
hist_oe_ = [4310.40, 5166.91, 6275.16, 7350.64]
hist_ds  = [524.83, 295.35, 781.78, 783.23]
hist_bo  = [3722.45, 6020.49, 7140.21, 7417.20]
hist_sub = [0.00, 0.00, 0.00, 0.00]
hist_lease = [0.00, 0.00, 0.00, 0.00]
hist_olp = [116.01, 176.78, 193.97, 209.16]   # = reported Total Liabilities - (Debt sec + Borrowings-other); ties BS CHECK to 0
for c, v in zip(HIST, hist_esc): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_oe_): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_ds):  put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_bo):  put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_sub): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_lease): put(ws, f'{c}14', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}9', f'={c}5/$B$52', 'formula')
    put(ws, f'{c}10', f'={c}9', 'formula')
    put(ws, f'{c}15', f'={c}11+{c}12+{c}13+{c}14', 'formula', bold=True)
    put(ws, f'{c}17', f'={c}7+{c}15+{c}16', 'formula', bold=True)

section(ws, 19, 'Assets')
label(ws, 20, 'Loans (Net Advances, net of ECL)')
label(ws, 21, 'Investments (Government of India securities / strips; amortised cost)')
label(ws, 22, 'Fixed Assets (PPE + ROU + Intangibles + CWIP + Investment property)')
label(ws, 23, 'Other Assets (bank bal. other + derivatives + other fin. + current-tax + DTA + non-fin.)')
label(ws, 24, 'Cash & Cash Equivalents (balancing item)')
label(ws, 25, 'Total Assets', bold=True)
hist_loan = [6822.20, 9685.07, 11686.79, 12984.78]
hist_inv  = [144.61, 107.69, 212.22, 227.14]
hist_fa   = [44.91, 64.35, 148.75, 160.35]
hist_oa   = [350.75, 297.27, 876.06, 799.57]
hist_cash = [1340.36, 1534.40, 1496.74, 1617.90]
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
rep_ta = [8702.83, 11688.78, 14420.56, 15789.74]
for c, v in zip(HIST, rep_ta): put(ws, f'{c}28', v, 'formula')
for c in ALLC:
    put(ws, f'{c}27', f'={c}20+{c}21', 'formula')
    put(ws, f'{c}30', f'={c}25-{c}17', 'check', numfmt=NUMFMT0)
note(ws, 31, 'Each FY23A-26A column ties to reported Total Assets to the rupee (Data Extract Section 1). "Fixed Assets" '
             '(row 22) = PP&E + right-of-use asset + other intangibles + capital work-in-progress (Rs 62-72 Cr FY25A/26A, '
             'the new head-office build) + investment property. "Other Assets" (row 23) is dominated by bank balances other '
             'than cash (term deposits, incl. Rs ~80 Cr held as securitisation credit enhancement) plus the deferred-tax '
             'asset (Rs 85.6 Cr FY26A), derivative MTM on the ECB hedge, other financial assets and current-tax assets. '
             '"Other Liabilities & Provisions" (row 16) = trade payables + other financial liabilities (incl. lease '
             'liabilities) + provisions + current-tax liab + other non-financial liab. FY27E-30E: Cash & Cash Equivalents '
             'is the balancing plug; CHECK = 0.00 every year. NOTE the plug runs elevated (~10-14% of assets) through the '
             're-levering phase - Five-Star raises debt (incl. an ADB ECB tranche) ahead of deployment.')

section(ws, 33, 'Memo: Borrowing Mix (%, of total borrowings) [AR2026 Liquidity-Risk disclosure p201 / Q1FY27 PPT]')
label(ws, 34, 'Bank Term Loans %')
label(ws, 35, 'Securitisation %')
label(ws, 36, 'External Commercial Borrowings (ECB) %')
label(ws, 37, 'Non-Convertible Debentures (NCD) %')
put(ws, 'E34', 0.677, numfmt=PCTFMT); put(ws, 'E35', 0.165, numfmt=PCTFMT)
put(ws, 'E36', 0.062, numfmt=PCTFMT); put(ws, 'E37', 0.093, numfmt=PCTFMT)
put(ws, 'B34', 0.66, numfmt=PCTFMT); put(ws, 'B35', 0.17, numfmt=PCTFMT)
put(ws, 'B36', 0.02, numfmt=PCTFMT); put(ws, 'B37', 0.14, numfmt=PCTFMT)
note(ws, 38, 'Borrowing mix Mar-26 (AR2026 funding-concentration disclosure): Term Loan 66.1% : Securitisation 16.1% : NCD '
             '9.3% : ECB 6.1%. ECB is scaling fast (2 tranches, one at 5.91% fully hedged, one at 4.20%; a further ADB '
             'tranche planned). 23 significant counterparties = 87.9% of borrowings; top-10 = 45.4%. Some Rs 209 Cr of '
             'borrowings + debt securities are personally guaranteed by promoter D Lakshmipathy (down from Rs 302 Cr FY25). '
             'Incremental borrowing cost ~8.5% (Q1FY27 all-in 8.33%); book CoF 8.80% Q1FY27 (9.21% FY26A). The instrument '
             'cost-of-funds build (Segment Profile Section 3) works off the two-bucket Debt-Securities / Borrowings-other '
             'split on rows 11-12.')

section(ws, 40, 'Memo: Market Reference')
label(ws, 41, 'BSE / NSE Scrip Code')
label(ws, 42, 'FV per share (Rs)')
label(ws, 43, 'Promoter / Shareholding (Jun-2026)')
label(ws, 44, 'Regulator')
label(ws, 45, 'Credit Rating')
ws['E41'] = 'BSE 543663 / NSE FIVESTAR'; ws['E41'].font = f_input()
ws['E42'] = 'Re 1'; ws['E42'].font = f_input()
ws['E43'] = 'Founder-promoter D Lakshmipathy (Chairman & MD); Promoter & Promoter Group ~18.4%, Foreign Corporates/FPI ~43%, Mutual Funds ~18%'; ws['E43'].font = f_input()
ws['E44'] = 'Reserve Bank of India - NBFC-ICC, Systemically Important Non-Deposit taking (Reg. B-07.00286). NHB CoR surrendered Jun-2020.'; ws['E44'].font = f_input()
ws['E45'] = 'ICRA AA (Stable) / CARE AA (Positive) / India Ratings AA (Positive) long-term; CARE A1+ short-term'; ws['E45'].font = f_input()
note(ws, 46, 'The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); '
             'enter a live quote for P/E, P/BV, P/ABV and dividend yield. NO equity capital raised since the Nov-2022 IPO; '
             'FV Re 1 throughout - NO split, NO bonus (equity share capital creeps up only on ESOP exercise). Maiden '
             'dividend declared for FY25A (Rs 2.00/sh, 200% of FV); Rs 2.00/sh again for FY26A (~5.4% payout).')

section(ws, 48, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 49, 'Net Advances (Loans) Growth Rate (%, YoY)')
label(ws, 50, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 51, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 52, 'Face Value (Rs)')
label(ws, 53, 'Investments (% of Total Borrowings)')
label(ws, 54, 'Other Assets (% of Net Advances)')
label(ws, 55, 'Fixed Assets Growth Rate (% p.a.)')
put(ws, 'B52', 1)
loan_g   = [0.20, 0.21, 0.20, 0.19]
bor_mult = [0.70, 0.80, 0.90, 1.00]
olp_pct  = [0.016, 0.016, 0.016, 0.016]
inv_pct  = [0.028, 0.026, 0.024, 0.022]
oa_pct   = [0.055, 0.050, 0.045, 0.042]
fa_g     = [0.12, 0.11, 0.10, 0.10]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}50', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}55', v, numfmt=PCTFMT)
note(ws, 57, 'Net Advances growth 20% -> 19% (FY26A on-book +11.1%; company FY27 guidance AUM ~20%; disbursement ~Rs 6,800 '
             'Cr the year). Borrowings / Net Advances multiple 0.63x (FY26A) -> 1.00x FY30E - THE central forecast call: '
             'management guides Gross D/E toward ~2.0x over 6-8 quarters (from 1.11x FY26A), which by FY30E implies gross '
             'D/E ~2.1-2.3x and pulls CRAR from ~52% down toward the mid-30s%. If the D/E glide is slower, RoE stays ~14-15% '
             'and CRAR stays >40% - raising / lowering row 50 is the key scenario lever. Other Liabilities ~1.6% of Net '
             'Advances (FY26A 1.61%). Investments 2.8% -> 2.2% of borrowings. Other Assets 5.5% -> 4.2% of Net Advances '
             '(FY26A 6.16% - the equity-funded liquidity book normalises as the balance sheet gears up). Fixed Assets '
             '+10-12%/yr (branch network 844 -> ~1,065 by FY30E + the head-office build). Cash & Bank is the balancing plug. '
             'Equity share capital held flat (no raise; ESOP dilution not modelled).')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'YIELD & FUNDING PROFILE (Five-Star reports ONE Ind AS 108 segment - lending within India)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Product & Borrower Mix (%, MD&A / investor-deck disclosure, non-GAAP MIS)')
label(ws, 5, 'Small Business Loans (secured, self-occupied residential collateral) - % of Gross AUM')
label(ws, 6, 'Small Housing / Home-improvement Loans - % of Gross AUM')
label(ws, 7, 'Self-Employed / Informal-Income borrowers - % of Gross AUM')
label(ws, 8, 'Southern India (AP + TN + TG + KA) - % of Gross loans')
label(ws, 9, 'Average Ticket Size (Rs Lakh, at origination)')
label(ws, 10, 'Average Loan-to-Value (%, at origination)')
sbl_pct = [0.97, 0.97, 0.96, 0.95]
shl_pct = [0.03, 0.03, 0.04, 0.05]
se_pct  = [1.00, 1.00, 1.00, 1.00]
south   = [0.90, 0.88, 0.86, 0.85]
ats     = [3.0, 3.2, 3.5, 4.0]
ltv     = [0.42, 0.42, 0.42, 0.42]
for c, v in zip(HIST, sbl_pct): put(ws, f'{c}5', v, numfmt=PCTFMT)
for c, v in zip(HIST, shl_pct): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(HIST, se_pct):  put(ws, f'{c}7', v, numfmt=PCTFMT)
for c, v in zip(HIST, south):   put(ws, f'{c}8', v, numfmt=PCTFMT)
for c, v in zip(HIST, ats):     put(ws, f'{c}9', v, numfmt=NUMFMT)
for c, v in zip(HIST, ltv):     put(ws, f'{c}10', v, numfmt=PCTFMT)
note(ws, 12, 'Five-Star discloses NO Ind AS 108 segment P&L - it is "primarily engaged in providing loans for business '
             'purposes, house renovation / extension purposes" and the CMD (CODM) reviews the business as a whole -> one '
             'reportable segment (AR2026 note 42 / AR2024 note 41). ~95% of AUM is small secured business loans, ~5% small '
             'housing / home-improvement; 100% of borrowers are self-employed / informal-income; every loan is secured by a '
             '(usually self-occupied) residential property at ~40-45% LTV; ATS ~Rs 3-5 lakh (mgmt targeting a drift toward '
             '~Rs 10 lakh). Geography: AP ~36%, TN ~28%, TG ~19%, plus MP / MH / UP / CG / RJ / GJ (branch adds now mostly '
             'Maharashtra). Because there is no segment P&L, the forecast (below) uses a single blended yield + '
             'two-instrument cost-of-funds build - the same method the PNB Housing / India Shelter / Aadhar / Aavas models '
             'use for a single-segment lender.')

section(ws, 14, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 15, 'Average Net Advances (Rs Cr)')
label(ws, 16, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 17, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 18, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 19, 'Memo: Model / Audited ratio (%)')
yld = [25.138, 25.644, 25.888, 25.367, 24.60, 24.00, 23.70, 23.50]
for c, v in zip(ALLC, yld):
    put(ws, f'{c}16', v / 100.0, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    if c == 'B':
        put(ws, f'{c}15', f'=AVERAGE({FY22_LOAN},BS!{c}20)', 'formula')
    else:
        put(ws, f'{c}15', f'=AVERAGE(BS!{p}20,BS!{c}20)', 'formula')
    put(ws, f'{c}17', f'={c}16*{c}15', 'formula', bold=True)
    put(ws, f'{c}18', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}19', f'=IFERROR({c}17/{c}18,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 21, 'Five-Star discloses a company-wide "portfolio yield" (on average AUM: 23.10% FY26A, 22.46% Q1FY27 exit) but '
             'no product-level yield. The blended yield here is calibrated on AVERAGE NET ADVANCES (BS Loans) so that yield '
             'x average book reproduces the audited Interest Income line (row 18) to ~100% by construction for FY23A-FY26A '
             '(row 19) - implied yields 25.14% / 25.64% / 25.89% / 25.37%. This runs ~1-2 pts above the deck "portfolio '
             'yield" because the deck denominator is gross AUM and statutory Interest Income also carries ~Rs 60-90 Cr/yr '
             'of bank-deposit and G-sec interest. FY27E-30E held 24.60% -> 23.50%: management says yield contraction is '
             '"largely done" - a further 10-15 bps over the next couple of quarters then settling ~22% contractual (~23.5% '
             'on this net-book basis), with spreads roughly flat. This Model Interest Income (row 17) DRIVES PL!row5 for '
             'FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 23, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 24, 'Debt Securities (NCD) - period-end balance (Rs Cr)')
label(ws, 25, 'Borrowings-other (bank TL + ECB + securitisation) - period-end (Rs Cr)')
label(ws, 26, 'Total Borrowings (check, = BS row 15)', bold=True)
label(ws, 28, 'Cost of Funds - Debt Securities / NCD (%)')
label(ws, 29, 'Cost of Funds - Borrowings-other (%, blended bank TL + ECB + securitisation) - back-solved')
label(ws, 30, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 32, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 33, 'Interest Expense - Borrowings-other (Rs Cr)')
label(ws, 34, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 35, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 36, 'Memo: Model / Audited ratio (%)')
for c in ALLC:
    put(ws, f'{c}24', f'=+BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}25', f'=BS!{c}12+BS!{c}13+BS!{c}14', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}26', f'={c}24+{c}25', 'formula', numfmt=NUMFMT0, bold=True)
cof_ds = [9.30, 9.30, 9.30, 9.30, 9.30, 9.20, 9.10, 9.00]
cof_bo = [7.390, 8.834, 9.390, 9.128, 9.00, 8.80, 8.70, 8.60]
for c, v in zip(ALLC, cof_ds): put(ws, f'{c}28', v / 100.0, numfmt=PCTFMT)
for c, v in zip(ALLC, cof_bo): put(ws, f'{c}29', v / 100.0, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    ds_prev = f'{FY22_DS}' if c == 'B' else f'{p}24'
    bo_prev = f'{FY22_BO}' if c == 'B' else f'{p}25'
    tot_prev = f'{FY22_BORTOT}' if c == 'B' else f'{p}26'
    put(ws, f'{c}30', f'=IFERROR({c}34/AVERAGE({tot_prev},{c}26),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'={c}28*AVERAGE({ds_prev},{c}24)', 'formula')
    put(ws, f'{c}33', f'={c}29*AVERAGE({bo_prev},{c}25)', 'formula')
    put(ws, f'{c}34', f'={c}32+{c}33', 'formula', bold=True)
    put(ws, f'{c}35', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}36', f'=IFERROR({c}34/{c}35,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 38, 'Five-Star discloses a blended book "cost of borrowing" (9.21% FY26A, 8.80% Q1FY27 exit; incremental ~8.5%) '
             'but no audited per-instrument rate. NCDs are ~9% of borrowings; the NCD rate is set at ~9.3% (coupons 9.10-'
             '12.75%) and the Borrowings-other rate (row 29) is BACK-SOLVED so that rate x AVERAGE(prior,current) balance '
             'reproduces the audited Finance Costs line (row 35) to ~100% for FY23A-FY26A (row 36) - implied blended CoF '
             '~7.8% / 8.9% / 9.4% / 9.1% FY23A-26A. FY23A/FY24A sit below the deck contractual CoB (~9.7%) because a '
             'two-point balance average understates a year of very rapid post-IPO borrowing growth. FY27E-30E: rates glide '
             '~10-15 bps lower each year as the repo-easing cycle and the growing lower-cost ECB share transmit; blended '
             'CoF eases ~9.1% -> ~8.6%. This Total (row 34) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited '
             'hardcode.')

section(ws, 40, '4. Company-Disclosed Operating Parameters (%, reference only) [Q1FY27 PPT p26 / p37]')
label(ws, 41, 'Portfolio Yield (company basis, on average AUM)')
label(ws, 42, 'Cost of Borrowing (company basis, book)')
label(ws, 43, 'Spread (company basis)')
label(ws, 44, 'Net Interest Margin (NIM = NII / average AUM, company basis)')
label(ws, 45, 'Total Cost to Income (company deck basis, incl. credit cost)')
label(ws, 46, 'Credit Cost (%, of average AUM, company basis)')
label(ws, 47, 'Return on Average AUM (PAT / avg loan portfolio, company basis)')
label(ws, 48, 'Return on Equity (PAT / avg net worth, company basis)')
co_yld = [0.2423, 0.2427, 0.2403, 0.2310]
co_cob = [0.1012, 0.0971, 0.0964, 0.0921]
co_spr = [0.1411, 0.1456, 0.1439, 0.1389]
co_nim = [0.2000, 0.2050, 0.2046, 0.1986]
co_cti = [0.3640, 0.3549, 0.3505, 0.4182]
co_ccb = [0.0033, 0.0067, 0.0083, 0.0171]
co_roa = [0.0862, 0.0842, 0.0818, 0.0868]
co_roe = [0.1503, 0.1760, 0.1868, 0.1606]
for cc, v in zip(HIST, co_yld): put(ws, f'{cc}41', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_cob): put(ws, f'{cc}42', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_spr): put(ws, f'{cc}43', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_nim): put(ws, f'{cc}44', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_cti): put(ws, f'{cc}45', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_ccb): put(ws, f'{cc}46', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_roa): put(ws, f'{cc}47', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_roe): put(ws, f'{cc}48', v, numfmt=PCTFMT)
note(ws, 50, 'Source: Q1FY27 PPT "Competitive Spreads" / "Financial Ratios" / 10-year snapshot. Five-Star quotes yield / '
             'cost / spread on an average-AUM basis, so portfolio yield (23-24%) runs below this tab\'s calibrated blended '
             'yield on the smaller net-advances base (25-26%). The critical feature of the FY22A-26A record: RoE climbed '
             '15.0% -> 18.7% (FY23A-FY25A) on operating leverage and rising financial leverage, then FELL to 16.1% in '
             'FY26A purely on the credit-cost spike (total cost-to-income jumped 35.1% -> 41.8% as loan losses tripled). '
             'The FY27+ thesis: credit cost normalises AND the balance sheet re-levers, roughly holding RoE ~15% against a '
             'still-compressing spread.')

section(ws, 52, '5. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 53, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 54, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 55, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    la = f'{FY22_LOAN}' if c == 'B' else f'BS!{p}20'
    bo = f'{FY22_BORTOT}' if c == 'B' else f'BS!{p}15'
    put(ws, f'{c}53', f'=IFERROR(PL!{c}5/AVERAGE({la},BS!{c}20),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}54', f'=IFERROR(PL!{c}7/AVERAGE({bo},BS!{c}15),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'={c}53-{c}54', 'formula', numfmt=PCTFMT)

section(ws, 57, '6. Subsidiary Snapshot (memo - none)')
label(ws, 58, 'Consolidation status')
ws['B58'] = ('Five-Star has NO subsidiary, associate or joint venture (AR2026 note 42 - "not required to prepare '
             'Consolidated financial statements"). Standalone == the whole entity; there is no consolidated memo column.')
ws['B58'].font = f_input()
ws.column_dimensions['B'].width = 52
note(ws, 60, 'Unlike some companion models where "consolidated" bundles a real operating subsidiary (Aptus, Piramal), '
             'Five-Star is a pure single-entity standalone lender. Standalone is the sole modelling basis.')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}17", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}34", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}73)', 'formula')
    put(ws, f'{c}15', f'={c}74', 'formula')
    put(ws, f'{c}16', f'={c}75*BS!{p}25', 'formula')
    put(ws, f'{c}30', f'={c}76*{c}23', 'formula', bold=True)
    put(ws, f'{c}34', f'={c}23-{c}30', 'formula', bold=True)
    put(ws, f'{c}35', f'={c}34', 'formula')
    put(ws, f'{c}38', f"={c}77*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}42', f'={c}34-{c}38', 'formula', bold=True)
    put(ws, f'{c}44', f'={c}42', 'formula')
    put(ws, f'{c}46', f'={c}78*{c}42', 'formula')
    put(ws, f'{c}47', 0, 'formula')
    put(ws, f'{c}51', f'={c}42-{c}48', 'formula', bold=True)
    put(ws, f'{c}52', f'={c}51', 'formula')
    put(ws, f'{c}56', 0, 'formula')
    put(ws, f'{c}60', f'={c}79', 'formula')
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}17', f'=IFERROR({c}16/BS!{p}25,"n/a")', 'formula', numfmt=PCTFMT)

###############################################################################
# BS forecast formulas
###############################################################################
ws = wb['BS']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5', 'formula')
    put(ws, f'{c}6', f'={p}6+PL!{c}51-PL!{c}61', 'formula')
    put(ws, f'{c}20', f'={p}20*(1+{c}49)', 'formula')
    put(ws, f'{c}15', f'={c}50*{c}20', 'formula')
    put(ws, f'{c}11', f'={c}15*($E$11/$E$15)', 'formula')
    put(ws, f'{c}13', 0, 'formula')
    put(ws, f'{c}14', 0, 'formula')
    put(ws, f'{c}12', f'={c}15-{c}11-{c}13-{c}14', 'formula')
    put(ws, f'{c}16', f'={c}51*{c}20', 'formula')
    put(ws, f'{c}21', f'={c}53*{c}15', 'formula')
    put(ws, f'{c}22', f'={p}22*(1+{c}55)', 'formula')
    put(ws, f'{c}23', f'={c}54*{c}20', 'formula')
    put(ws, f'{c}24', f'={c}17-{c}20-{c}21-{c}22-{c}23', 'formula')

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & PROVISIONING - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Gross Advances, GNPA & NNPA (RBI Note L "Movement of NPAs (Stage 3 assets)")')
label(ws, 5, 'Gross Advances (model base = BS Loans, net-of-ECL proxy per house convention)')
label(ws, 6, 'Gross Stage 3 / GNPA (%, of Gross Advances)')
label(ws, 7, 'Net Stage 3 / NNPA (%, of Net Advances)')
label(ws, 8, 'Gross Stage 3 / GNPA (Rs Cr) = GNPA% x Gross Advances')
label(ws, 9, 'Provision Coverage Ratio, PCR (%) = Stage-3 ECL / Gross Stage 3')
label(ws, 10, 'Stage-3 ECL Provision (Rs Cr) = PCR x Gross Stage 3')
label(ws, 11, 'Net Stage 3 (Rs Cr) = Gross Stage 3 - Stage-3 ECL Provision')
label(ws, 12, 'Implied NNPA % check = Net Stage 3 / (Gross Advances - Stage-3 ECL)')
for c in ALLC:
    put(ws, f'{c}5', f'=+BS!{c}20', 'formula')
    put(ws, f'{c}8', f'={c}6*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}9*{c}8', 'formula')
    put(ws, f'{c}11', f'={c}8-{c}10', 'formula')
    put(ws, f'{c}12', f'=IFERROR({c}11/({c}5-{c}10),"n/a")', 'formula', numfmt=PCTFMT)
gnpa = [0.0136, 0.0138, 0.0179, 0.0337, 0.0290, 0.0240, 0.0210, 0.0190]
pcr  = [0.4933, 0.5427, 0.5131, 0.4140, 0.4300, 0.4500, 0.4700, 0.4800]
for c, v in zip(ALLC, gnpa): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, pcr):  put(ws, f'{c}9', v, numfmt=PCTFMT)
nnpa = [0.0069, 0.0063, 0.0088, 0.0200]
for c, v in zip(HIST, nnpa): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}7', f'={c}12', 'formula', numfmt=PCTFMT)
note(ws, 14, 'GNPA / NNPA on BS net Loans, from the RBI-disclosure "Movement of NPAs (Stage 3 assets)" note (Stage 3 == '
             'NPA, no RBI / Ind-AS divergence). GNPA 1.36% -> 1.38% -> 1.79% -> 3.37% FY23A-26A; GNPA Rs Cr 93.9 / 132.8 / '
             '212.3 / 446.1. The FY25A->FY26A step-up (and the FY26A PAT-flat outcome) is the whole story: micro-LAP stress '
             'after the ~200 bps Oct-2024 lending-rate cut + MFI-sector customer-overlap deleveraging. NNPA 0.69 / 0.63 / '
             '0.88 / 2.00%. PCR (Stage-3 ECL / Stage-3 gross) is a structurally LOW 41-54% - every loan is fully '
             'mortgage-secured at ~40-45% LTV on self-occupied residential property, so ECL only covers the '
             'post-realisation shortfall (do NOT "fix" - mirrors India Shelter / Aptus mortgage-collateral logic). PCR '
             'actually FELL FY26A (51.3% -> 41.4%) as the Stage-3 pool more than doubled faster than provisions. FY27E-30E: '
             'GNPA 2.90% -> 1.90% (Q1FY27 3.46% but 1+DPD / 30+DPD already improving 40-60 bps QoQ; guidance GNPA <3% FY27); '
             'PCR rebuilt 43% -> 48%.')

section(ws, 16, '2. Credit Cost (cross-reference to PL)')
label(ws, 17, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
label(ws, 18, 'Credit Cost (bps)')
for c in ALLC:
    put(ws, f'{c}17', f'=+PL!{c}40', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'={c}17*10000', 'formula', numfmt='#,##0.0')
note(ws, 20, 'Credit cost (P&L impairment / average gross advances) ran 0.33% / 0.65% / 0.80% / 1.75% FY23A-26A (company '
             '"loan losses % of average loan portfolio" 0.33 / 0.67 / 0.83 / 1.71%). FY26A impairment Rs 216.3 Cr included '
             'Rs 154.8 Cr of write-offs (FY25A Rs 54.2 Cr) - "technical" write-offs taken for tax / balance-sheet '
             'positioning, with recoveries continuing (~Rs 7-8 Cr in Q1FY27). FY27E-30E holds 1.80% -> 1.20%: FY27 '
             'guidance is 1.7-1.9% of AUM "trending towards the lower end", with write-offs Rs 225-250 Cr and target ECL '
             'coverage 1.75-1.8% of AUM; the model then normalises toward the pre-stress ~1.2% by FY30E.')

section(ws, 22, '3. Ind-AS Stage 1/2/3 Detail (Rs Cr; MD&A stage table + Q1FY27 PPT ECL Provisioning page)')
label(ws, 23, 'Stage 1 (0-30 dpd) - Gross Carrying')
label(ws, 24, 'Stage 1 - ECL Provision')
label(ws, 25, 'Stage 2 (31-90 dpd) - Gross Carrying')
label(ws, 26, 'Stage 2 - ECL Provision')
label(ws, 27, 'Stage 3 (90+ dpd / NPA) - Gross Carrying')
label(ws, 28, 'Stage 3 - ECL Provision')
label(ws, 29, 'Total on-book - Gross Carrying')
label(ws, 30, 'Total on-book - ECL Provision')
label(ws, 31, 'PCR - Stage 1 (%)')
label(ws, 32, 'PCR - Stage 2 (%)')
label(ws, 33, 'PCR - Stage 3 (%)')
label(ws, 34, 'Total ECL / Gross Carrying (%)')
stg_cols = ['C', 'D', 'E']   # FY24A FY25A FY26A
s1g = [9515.30, 10730.56, 11546.82]
s1p = [37.11, 36.49, 15.80]
s2g = [133.05, 934.17, 1231.73]
s2p = [10.75, 47.74, 42.70]
s3g = [132.84, 212.32, 446.10]
s3p = [72.09, 108.94, 184.70]
tg  = [9781.19, 11877.05, 13224.65]
tp  = [119.95, 193.17, 243.20]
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
note(ws, 36, 'Stage split from the MD&A "asset classification" table (gross POS, Rs Cr) + the Q1FY27 PPT "ECL Provisioning" '
             'page (Mar-26 stage ECL). FY24A stage-2 / stage-1 gross are estimates split off the MD&A % (S2 ~1.4% of book) '
             'as AR2024 tables render rotated in extraction; FY25A/FY26A are as-disclosed. ECL coverage by stage (company '
             'disclosure, "proportion of ECL across stages"): FY23A 0.33 / 7.01 / 49.33% ; FY24A 0.39 / 8.08 / 54.27% ; '
             'FY25A 0.34 / 5.11 / 51.31% ; FY26A 0.14 / 3.46 / 41.40%. Stage 2 ballooned FY25A (Rs 934 Cr, 7.9% of book) and '
             'again FY26A (Rs 1,232 Cr, 9.3%) - the leading indicator of the stress; its coverage was cut as management '
             'leaned on the mortgage collateral rather than P&L provisions. Reference detail - the forecast stage build is '
             'driven off the GNPA%/PCR rows 6/9 above, not rolled forward from this table.')

section(ws, 38, '4. Movement of Gross & Net NPA (Rs Cr; AR2026 RBI Note L)')
label(ws, 39, 'Gross NPA - opening / additions / reductions / closing (FY26A)')
label(ws, 40, 'Net NPA - opening / additions / reductions / closing (FY26A)')
label(ws, 41, 'NPA provision - opening / additions / write-off & write-back / closing (FY26A)')
ws['B39'] = '212.32  /  419.10  /  (185.32)  /  446.10'; ws['B39'].font = f_input()
ws['B40'] = '103.37  /  171.14  /  (13.10)  /  261.42'; ws['B40'].font = f_input()
ws['B41'] = '108.94  /  247.96  /  (172.22)  /  184.68'; ws['B41'].font = f_input()
ws.column_dimensions['B'].width = 46
note(ws, 43, 'RBI Note L movement (Rs Cr, restated from Lakhs). FY26A gross-NPA additions Rs 419.1 Cr against reductions '
             'Rs 185.3 Cr (incl. write-offs Rs 154.8 Cr) took closing gross NPA to Rs 446.1 Cr (1.79% -> 3.37% of net '
             'advances). Net NPA Rs 261.4 Cr (2.00%). NO RBI / Ind-AS asset-classification divergence (Stage 3 == NPA). '
             'No gold loans, no loans against shares. No purchased NPAs, no ARC sales. Restructured book negligible.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI, NBFC-ICC) - ABSOLUTES FULLY DISCLOSED')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base')
label(ws, 5, 'Tier I Capital (Rs Cr) - as disclosed (AR "Regulatory capital" note)')
label(ws, 6, 'Tier II Capital (Rs Cr) - as disclosed (nil every year)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [3908.61, 4725.83, 5772.54, 6651.82]
hist_t2 = [0.00, 0.00, 0.00, 0.00]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Annual Tier II Increment (Rs Cr)')
t2_inc = [0, 0, 0, 0]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}51-PL!{c}61', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 11, 'Five-Star discloses the FULL capital-adequacy set (Tier I, Tier II, RWA, CRAR absolutes) in every AR '
             '"Regulatory capital" note - contrast Aavas / India Shelter where only the %s are disclosed and the absolutes '
             'must be derived. So this tab uses the disclosed figures directly: Tier I Rs 3,908.6 / 4,725.8 / 5,772.5 / '
             '6,651.8 Cr FY23A-26A; Tier II = Rs 0 every year (NO subordinated or perpetual debt ever). FY27E-30E: Tier I '
             'rolls prior + PAT - Dividend; Tier II held at 0. NO equity raise modelled (none since the Nov-2022 IPO).')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x) - forecast input')
label(ws, 16, 'Risk Weighted Assets (Rs Cr) - as disclosed (hist.) / driven (fcst)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
rep_rwa = [5818.98, 9357.61, 11521.71, 12819.06]
for c, v in zip(HIST, rep_rwa): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}25', 'formula')
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.82, 0.84, 0.85, 0.86]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 19, 'Disclosed RWA (Rs Cr): FY23A 5,819 / FY24A 9,358 / FY25A 11,522 / FY26A 12,819. RWA / Total Assets stepped '
             'up 0.67x (FY23A - IPO cash still undeployed) -> ~0.80x (FY24A-26A) as the book grew into the balance sheet. '
             'FY27E-30E holds 0.82x -> 0.86x, drifting up as the equity-funded liquidity cushion shrinks and the balance '
             'sheet re-levers.')

section(ws, 21, '3. Capital Adequacy Ratios')
label(ws, 22, 'Tier I (%)')
label(ws, 23, 'Tier II (%)')
label(ws, 24, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 25, 'RBI Minimum CRAR (%)')
label(ws, 26, 'CRAR - as reported (audited disclosure)')
for c in ALLC:
    put(ws, f'{c}22', f'={c}5/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'={c}6/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'={c}22+{c}23', 'formula', numfmt=PCTFMT, bold=True)
    put(ws, f'{c}25', 0.15, 'input', numfmt=PCTFMT)
rep_crar = [0.6717, 0.5050, 0.5010, 0.5189]
for c, v in zip(HIST, rep_crar): put(ws, f'{c}26', v, numfmt=PCTFMT)
note(ws, 27, 'Historical CRAR (67.17 / 50.50 / 50.10 / 51.89% FY23A-26A - row 26, audited) is reproduced by row 24 to the '
             'basis point (Tier I disclosed, RWA disclosed). The FY23->FY24 fall (67% -> 50%) is the post-IPO cash being '
             'deployed into loans; FY25A/FY26A broadly flat ~50-52% as ~15-18% RWA growth roughly matches ~17% net-worth '
             'compounding on near-full retention. FY27E-30E: CRAR falls toward the MID-30s% as the balance sheet re-levers '
             '(borrowings / advances 0.63x -> 1.00x; management guides Gross D/E toward ~2.0x) - still >2x the RBI 15% '
             'minimum, so NO capital raise is required or modelled through FY30E. This is the single biggest driver of the '
             'forecast RoE: rising leverage roughly offsets a compressing spread and a still-normalising credit cost, keeping RoE ~15%.')

section(ws, 29, '4. Q1FY27A Reference (quarter ended 30-Jun-2026, standalone) [Q1FY27 PPT / call]')
label(ws, 30, 'Net Worth - standalone (Rs Cr)')
label(ws, 31, 'Gross Debt / Equity (x)')
label(ws, 32, 'CRAR (%)')
label(ws, 33, 'Total Liquidity (unencumbered cash + undrawn sanctions, Rs Cr)')
put(ws, 'B30', 7653.0, numfmt=NUMFMT0); put(ws, 'B31', 1.03, numfmt=XRAT)
put(ws, 'B32', 0.51, numfmt=PCTFMT); put(ws, 'B33', 2297.0, numfmt=NUMFMT0)
note(ws, 34, 'Reference only [Q1FY27 PPT / call, 27-Jul-2026]. Net worth ~Rs 7,653 Cr (Jun-26). Gross D/E 1.03x (down QoQ '
             'on the Rs 2,714 Cr Q1 PAT retention). Total liquidity Rs 22,972 Mn = unencumbered cash Rs 18,472 Mn + '
             'undrawn sanctions Rs 4,500 Mn; positive cumulative ALM across every bucket. Management: "adequate debt lines '
             'available for future leverage"; targeting Gross D/E ~2.0x over 6-8 quarters.')

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))
def da_prev(c): return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'STANDALONE AUM BUILD (Rs Cr) + FRANCHISE METRICS')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. Gross AUM Roll-Forward')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'AUM-vs-BS gap (= ECL allowance on loans; Five-Star does negligible off-book) (Rs Cr)')
label(ws, 7, 'Gross AUM (= gross on-book loan portfolio, ex-ECL)', bold=True)
label(ws, 8, 'Average Gross AUM (Rs Cr)')
label(ws, 9, 'Gross AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 12984.78)
put(ws, 'B6', 239.87)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.16, 0.14, 0.13, 0.12]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}20', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 12,984.78 Cr (BS Loans); the Rs 239.87 Cr "gap" is just the ECL '
             'allowance on loans - Five-Star reconciles to a disclosed Gross AUM / loan portfolio of Rs 13,224.6 Cr (deck), '
             'i.e. AUM == gross on-book loans. Unlike the affordable-HFC models there is NO material direct-assignment '
             'off-book pool (securitised pools stay on balance sheet). FY27E-30E: on-book from the BS build; the gap grows '
             'with the ECL coverage. Row 7 feeds the Executive Summary AUM line and the ~20%-AUM-growth guidance check.')

section(ws, 13, '2. Franchise & Volume Metrics (standalone, as disclosed)')
label(ws, 14, 'Disbursements (Rs Cr)')
label(ws, 15, 'Disbursements Growth (%, YoY)')
label(ws, 16, 'Branch Network (nos.)')
label(ws, 17, 'Employees (nos.)')
label(ws, 18, 'Active Loan Accounts (nos.)')
label(ws, 19, 'Gross AUM / Branch (Rs Cr)')
disb    = [4675.7, 6500, 7600, 8900, 10400]
disb_g  = [None, 0.39, 0.17, 0.17, 0.17]
branch  = [844, 900, 960, 1015, 1065]
emp     = [14159, 15200, 16300, 17400, 18500]
accts   = [490000, 560000, 640000, 725000, 815000]
for c, v in zip(DA_ALL, disb):   put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, disb_g):
    if v is not None: put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(DA_ALL, branch): put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, emp):    put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, accts):  put(ws, f'{c}18', v, numfmt=NUMFMT0)
for c in DA_ALL:
    put(ws, f'{c}19', f'={c}7/{c}16', 'formula', numfmt=NUMFMT)
note(ws, 21, 'FY26A actuals: disbursements Rs 4,675.7 Cr (-5.9% YoY - the deliberate FY26 slowdown on tighter approval '
             'rates), 844 branches (856 at Q1FY27, adds mostly Maharashtra), 14,159 employees (14,497 Q1FY27), ~4.9 lakh '
             'active loan accounts (crossed 500k Jun-2026 - 502,884). FY27E-30E: disbursements +39% FY27E to ~Rs 6,500 Cr '
             '(guidance ~Rs 6,800 Cr; Q1FY27 Rs 1,496 Cr, +23% QoQ / +16% YoY) then +17%/yr; branch adds ~50-60/yr '
             '(844 -> ~1,065 by FY30E). New product launch expected within 3-6 months could lift the AUM-growth path above '
             'the ~20% modelled here.')

section(ws, 23, '3. Memo: Annual History (Rs Cr) [Q1FY27 PPT p22 "10-Year Financial Snapshot"]')
ws['B24'] = 'FY22A'; ws['C24'] = 'FY23A'; ws['D24'] = 'FY24A'; ws['E24'] = 'FY25A'; ws['F24'] = 'FY26A'
for cc in ['B24', 'C24', 'D24', 'E24', 'F24']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 25, 'Disbursements (Rs Cr)')
label(ws, 26, 'Gross AUM (Rs Cr)')
label(ws, 27, 'Branches (nos.)')
label(ws, 28, 'PAT - standalone (Rs Cr)')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [1756.2, 3391.4, 4881.4, 4969.7, 4675.7]): put(ws, f'{cc}25', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [5067.1, 6914.8, 9640.6, 11877.0, 13224.6]): put(ws, f'{cc}26', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [299, 373, 520, 748, 844]): put(ws, f'{cc}27', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [453.54, 603.50, 835.92, 1072.49, 1098.75]): put(ws, f'{cc}28', v, numfmt=NUMFMT0)
note(ws, 30, 'Gross AUM 4-yr CAGR (FY22A-26A) ~27% (Rs 5,067 -> 13,225 Cr). PAT CAGR ~25% (Rs 454 -> 1,099 Cr) but FLAT '
             'FY25A->FY26A (+2%) as loan losses tripled. Branch count 299 -> 844 (network built well ahead of the book). '
             'FY22A-FY25A from the Q1FY27 PPT 10-year snapshot; FY26A from AR2026 + the Q1FY27 deck.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - FIVE-STAR BUSINESS FINANCE (Rs Cr) - company investor-deck presentation basis')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 investor PPTs, "Profit & Loss Account" pages [Data Extract Section 7]. The company P&L '
            'grouping here differs from the audited standalone PL tab - it GROSSES interest income (splitting out penal '
            'interest, ICD interest, investment interest and processing fees) and books bad-debt / write-off recoveries in '
            '"Fee & Other income" (the statutory accounts net these). Carried as-disclosed for trend visibility - it will '
            'NOT foot to the statutory PL tab. NO exceptional items in any quarter.')

qd = {
 6:  ('Loan Portfolio / AUM (Rs Cr)', [12457.8, 12847.1, 12964.1, 13224.6, 13721.8]),
 7:  ('Interest Income (deck, gross)', [764.7, 774.3, 797.4, 797.5, 809.6]),
 8:  ('Net Gain on Fair Value Changes', [12.4, 15.1, 7.6, 7.4, 7.8]),
 9:  ('Fee & Other Income (incl. bad-debt recoveries)', [14.1, 17.2, 17.1, 21.2, 21.3]),
 10: ('Total Income (deck)', [791.2, 806.5, 822.2, 826.1, 838.7]),
 11: ('Interest Expense', [-187.3, -180.0, -188.5, -181.4, -171.5]),
 12: ('Net Interest Income', [603.9, 626.5, 633.7, 644.7, 667.2]),
 13: ('Operating Expenses', [201.1, 193.6, 207.8, 227.1, 243.5]),
 14: ('Pre-Provisioning Operating Profit', [402.8, 432.9, 425.9, 417.6, 423.7]),
 15: ('Credit Cost', [47.8, 51.0, 57.1, 60.4, 61.8]),
 16: ('Profit Before Tax', [355.0, 381.9, 368.8, 357.1, 362.0]),
 17: ('Profit After Tax', [266.3, 286.1, 277.0, 269.3, 271.4]),
 18: ('EPS - Basic (Rs, non-annualised)', [9.04, 9.72, 9.41, 9.14, 9.19]),
 19: ('Book Value per Share (Rs)', [219.93, 228.85, 236.95, 249.89, 256.14]),
 20: ('Gross NPA / Stage 3 (%)', [0.0246, 0.0264, 0.0318, 0.0337, 0.0346]),
 21: ('Net NPA / Stage 3 (%)', [0.0125, 0.0146, 0.0194, 0.0200, 0.0210]),
 22: ('PCR - Stage 3 (%)', [0.5002, 0.4519, 0.3984, 0.4140, 0.4014]),
 23: ('PCR - overall AUM (%)', [0.0194, 0.0189, 0.0183, 0.0184, 0.0178]),
 24: ('30+ DPD (%)', [0.1131, 0.1217, 0.1281, 0.1269, 0.1238]),
 25: ('1+ DPD (%)', [0.1756, 0.1833, 0.1823, 0.1731, 0.1670]),
 26: ('Credit Cost / avg AUM (%, non-annualised)', [0.0158, 0.0160, 0.0176, 0.0188, 0.0185]),
 27: ('Total Cost to Income (%, deck)', [0.4134, None, None, 0.4471, 0.4586]),
 28: ('NIM (%, on avg AUM, deck)', [0.1999, None, None, 0.2007, 0.1997]),
 29: ('RoAA (%, annualised, PAT / avg loan portfolio)', [0.0880, None, None, 0.0837, 0.0811]),
 30: ('RoE (%, annualised)', [0.1657, None, None, 0.1509, 0.1446]),
 31: ('CRAR (%)', [None, None, None, 0.5189, None]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None:
            continue
        if r in range(20, 32):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        else:
            put(ws, f'{c}{r}', v, numfmt=NUMFMT)
ws.column_dimensions['A'].width = 50
note(ws, 33, 'The quarterly shape: PAT was essentially FLAT across the five quarters (Rs 266 Cr Q1FY26 -> Rs 271 Cr '
             'Q1FY27, +2% YoY) - NII grew ~10% YoY but credit cost rose ~30% YoY and opex ~21% YoY (competitive employee '
             'comp). Total cost-to-income deteriorated 41.3% -> 45.9%. Asset quality PEAKED in Q4FY26 / early Q1FY27 and is '
             'now turning: 1+DPD 17.56% -> 16.70%, 30+DPD 12.81% (Q3FY26 peak) -> 12.38%, slippage 1.09% (Q3FY26) -> 0.70%. '
             'Spread held (13.66% Q1FY27, +3 bps QoQ) as a 15 bps CoF drop outran a 12 bps yield drop. RoE 16.6% -> 14.5%, '
             'RoAA 8.8% -> 8.1%. CRAR ~52% (Mar-26).')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'FIVE-STAR BUSINESS FINANCE - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 750
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is '
            'in Rs Crore. Percentages, x-ratios and per-share (Rs) values are unaffected. CMP (B3) is a manual reference '
            'price - not in any filing; edit for a live quote. It is preserved automatically across model rebuilds.')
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
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}20*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}34*10', 'formula')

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
        put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (22, 25, 31)))

section(ws, 33, 'Growth Matrix - P&L (%, YoY)')
set_years(ws, 33, ALLC, YALL)
for r in [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
    label(ws, r + 27, ws[f'A{r}'].value)
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 27}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 46, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 46, ALLC, YALL)
for r in [22, 23, 27, 31]:
    put(ws, f'A{r + 25}', ws[f'A{r}'].value); ws[f'A{r + 25}'].font = f_formula()
    for c in FCST + ['C', 'D', 'E']:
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
    put(ws, f'{c}59', f"=+'Asset Quality'!{c}6", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}60', f"=+'Asset Quality'!{c}7", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}61', f"=+'Asset Quality'!{c}9", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}62', f"=+'Asset Quality'!{c}10*10", 'formula')
    put(ws, f'{c}63', f"=+'Asset Quality'!{c}17", 'formula', numfmt=PCTFMT)

section(ws, 65, 'Yields / Costs / Margins')
set_years(ws, 65, ALLC, YALL)
label(ws, 66, 'Yield on Advances (%, = Interest Income / Avg Net Advances)')
label(ws, 67, 'Cost of Funds (%, = Finance Costs / Avg Total Borrowings)')
label(ws, 68, 'Spread (%) = Yield - Cost of Funds')
label(ws, 69, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 70, 'NTI / Average Total Assets (%)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}66', f"=+'Segment Profile'!{c}53", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Segment Profile'!{c}54", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f'={c}66-{c}67', 'formula', numfmt=PCTFMT)
    if c == 'B':
        put(ws, f'{c}69', f'=IFERROR({c}9/(BS!{c}27*10),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f'=IFERROR({c}11/(BS!{c}25*10),"n/a")', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}69', f'=IFERROR({c}9/(AVERAGE(BS!{p}27,BS!{c}27)*10),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f'=IFERROR({c}11/(AVERAGE(BS!{p}25,BS!{c}25)*10),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 72, 'Other Operating Indicators')
set_years(ws, 72, ALLC, YALL)
label(ws, 73, 'Cost to Net Total Income (%, = Total Opex / NTI)')
label(ws, 74, 'Interest Income / Total Income (%)')
label(ws, 75, 'Non-Interest Income / Net Total Income (%)')
label(ws, 76, 'Debt-Equity Ratio (x) = Total Borrowings / Net Worth')
label(ws, 77, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}73', f"=+PL!{c}32", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'=IFERROR({c}7/({c}7+{c}10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'=IFERROR({c}10/{c}11,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}76', f'={c}23/{c}22', 'formula', numfmt=XRAT)
    put(ws, f'{c}77', f'={c}31/{c}22', 'formula', numfmt=XRAT)

section(ws, 79, 'Capital Adequacy')
set_years(ws, 79, ALLC, YALL)
label(ws, 80, 'CRAR (%)')
label(ws, 81, 'Tier I (%)')
label(ws, 82, 'RWA / Total Assets (x)')
for c in ALLC:
    put(ws, f'{c}80', f"=+'Capital Adequacy'!{c}24", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f"=+'Capital Adequacy'!{c}22", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f"=+'Capital Adequacy'!{c}17", 'formula', numfmt=XRAT)

section(ws, 84, 'Valuation Table')
set_years(ws, 84, ALLC, YALL)
for lab, r in [('Net Profit (Rs Mn)', 85), ('Shares in Issue (Mn, FV Re 1)', 86), ('EPS (Rs)', 87),
               ('EPS Growth (%)', 88), ('PE (x)', 89), ('Book Value per Share (Rs)', 90), ('P/BV (x)', 91),
               ('Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares', 92), ('P/ABV (x)', 93),
               ('ROAA (%) = PAT / Average Total Assets', 94), ('ROAE (%) = PAT / Average Net Worth', 95),
               ('Dividend Per Share (Rs)', 96), ('Dividend Yield (%)', 97)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}85', f'={c}17', 'formula')
    put(ws, f'{c}86', f'=+BS!{c}10*10', 'formula')
    put(ws, f'{c}87', f'=+PL!{c}66', 'formula')
    put(ws, f'{c}88', f'=IFERROR({c}87/{p}87-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}89', f'=IF(ISNUMBER($B$3),$B$3/{c}87,"n.m.")', 'formula')
    put(ws, f'{c}90', f'={c}22/{c}86', 'formula')
    put(ws, f'{c}91', f'=IF(ISNUMBER($B$3),$B$3/{c}90,"n.m.")', 'formula')
    put(ws, f'{c}92', f"=({c}22-'Asset Quality'!{c}11*10)/{c}86", 'formula')
    put(ws, f'{c}93', f'=IF(ISNUMBER($B$3),$B$3/{c}92,"n.m.")', 'formula')
    if c == 'B':
        put(ws, f'{c}94', f'={c}17/{c}31', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}95', f'={c}17/{c}22', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}94', f'={c}17/AVERAGE({p}31,{c}31)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}95', f'={c}17/AVERAGE({p}22,{c}22)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}96', f'=+PL!{c}60', 'formula')
    put(ws, f'{c}97', f'=IF(ISNUMBER($B$3),{c}96/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 99, 'CMP (B3) is a manual reference price (not a filed source). Enter a live quote for PE / P-BV / P-ABV / '
             'Dividend-Yield. EPS ties as-reported basic (Rs 20.71 / 28.64 / 36.61 / 37.31 FY23A-26A - FV Re 1, no split). '
             'Book Value per Share FY26A = Rs 250 (net worth Rs 7,380.15 Cr / 29.52 Cr shares). ROAE ties close to the '
             'company-reported RoE (15.0 / 17.6 / 18.7 / 16.1% FY23A-26A). Dividend yield uses the Rs 2.00 FY26A DPS.')

section(ws, 101, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 101, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 102), ('Less: Cost of Funds (Finance Costs)', 103),
               ('Net Interest Margin', 104), ('Add: Non-Interest & Other Income', 105),
               ('Less: Operating Expenses', 106), ('Less: Impairment / Credit Cost', 107),
               ('PBT Margin', 108), ('Less: Tax', 109),
               ('ROAA', 110), ('Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth', 111),
               ('ROAE (%) = ROAA x Leverage', 112)]:
    label(ws, r, lab, bold=(r == 112))
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}31,{c}31)' if c != 'B' else f'{c}31'
    basenw = f'AVERAGE({p}22,{c}22)' if c != 'B' else f'{c}22'
    put(ws, f'{c}102', f'={c}7/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}103', f'={c}8/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}104', f'={c}102-{c}103', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}105', f'={c}10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}106', f'={c}12/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}107', f'={c}14/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}108', f'={c}104+{c}105-{c}106-{c}107', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}109', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}110', f'={c}108-{c}109', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}111', f'={base}/{basenw}', 'formula', numfmt=XRAT)
    put(ws, f'{c}112', f'={c}110*{c}111', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 114, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. ROAA ~8.5% (FY23A-25A) then ~7.5% FY26A on the credit-cost '
              'spike; leverage (avg assets / avg equity) only ~1.9-2.3x - Five-Star runs an EXCEPTIONALLY under-levered '
              'balance sheet (CRAR ~52%). That is the forecast opportunity: ROAA drifts DOWN as the spread compresses and '
              'leverage rises, but ROAE HOLDS ~15% because the rising equity multiplier offsets it (management '
              'guides Gross D/E toward ~2.0x). FY23A (col B) uses closing balances only (no FY22A average base on this tab).')

section(ws, 116, 'Reference - FY27 Guidance & Strategy (Q1FY27 earnings call, 27-Jul-2026)')
label(ws, 117, 'Loan / AUM Growth')
label(ws, 118, 'Yield / Spread / Cost of Funds')
label(ws, 119, 'Asset Quality / Credit Cost')
label(ws, 120, 'Operating Leverage')
label(ws, 121, 'Capital / Leverage')
label(ws, 122, 'Strategy')
ref = {
 117: 'FY27 AUM growth ~20% ("the 20% loan growth guidance stays"); disbursement ~Rs 6,800 Cr the year. Q1FY27 '
      'disbursement Rs 1,496 Cr (+23% QoQ, +16% YoY - "historical best"); AUM Rs 13,722 Cr (+4% QoQ, +10% YoY). A new '
      'product launch within 3-6 months could lift the growth path above 20%.',
 118: 'Yield contraction "largely done" - a further 10-15 bps over the next couple of quarters, settling ~22-22.25% '
      '(contractual); disbursement yield 21.5-23%. Spreads flat absent policy moves. Incremental borrowing cost ~8.5%; '
      'book CoF 8.80% Q1FY27 (9.21% FY26A), could ease 10-15 bps. Additional ADB ECB tranche planned.',
 119: 'FY27 credit cost 1.7-1.9% of AUM, "trending towards the lower end (1.7%)". GNPA to fall BELOW 3%. Write-offs '
      'Rs 225-250 Cr for FY27 (~Rs 55-60 Cr/quarter, "technical", recoveries continue). Target ECL coverage 1.75-1.8% of '
      'AUM. Slippages, credit cost and NPLs all "trending downwards for quarters to come".',
 120: 'Opex / assets 5.75-6.0% for FY27 (FLAT, elevated employee compensation on new-competitor pressure). Operating '
      'leverage kicks in "from FY28 onwards" - steady-state cost-to-assets 5.25-5.5%. Business / collections verticals '
      'split, lifting productivity; AUM per employee to trend up.',
 121: 'CRAR ~52% (Mar-26) vs 15% RBI minimum - NO equity raise contemplated. Gross D/E 1.11x FY26A / 1.03x Q1FY27; '
      'management targets ~2.0x over 6-8 quarters ("higher leverage ... to maximise shareholder returns"). RoAA will '
      'compress as leverage rises; RoE roughly held ~15%. Maiden dividend Rs 2/sh FY25A & FY26A (~5.4% payout).',
 122: 'Ticket-size mix target ~25% (<Rs 3 lakh) / ~50% (Rs 3-5 lakh) / ~25% (>Rs 5 lakh), ATS drifting toward ~Rs 10 '
      'lakh over time. ~50-60 branch adds/yr, mostly Maharashtra / newer states. Single-product concentration was the '
      'FY26 lesson - diversification via one new product in 3-6 months.',
}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 48
note(ws, 124, 'The FY27E-30E drivers are calibrated to this Q1FY27 guidance plus Five-Star\'s FY23A-26A ratio history. '
              'Model FY27E output (see Executive Summary): Loans growth 20%, blended yield ~24.6%, implied spread ~15.7% '
              '(model net-book basis) / ~13.7% (company AUM basis), credit cost ~1.8%, Cost/NTI ~34%, RoAA ~7%, RoE '
              '~15%, EPS ~Rs 40; CRAR eases to ~48% (FY27E) and ~35% (FY30E). KEY JUDGEMENT: the ~flat-to-slightly-up RoE is '
              'driven by RE-LEVERING (borrowings / net advances 0.63x -> 1.00x; Gross D/E toward ~2.0x per guidance), NOT '
              'by margin - if Five-Star gears up more slowly, forecast RoE stays ~14-15% and CRAR stays >40%. BS row 50 '
              '(borrowings / advances multiple) is the primary scenario lever; Asset Quality rows 6/9 (GNPA% / PCR) and '
              'PL row 77 (credit cost) are the asset-quality-normalisation levers.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'FIVE-STAR BUSINESS FINANCE LTD - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for Five-Star Business Finance Ltd (NSE: FIVESTAR / BSE: '
            '543663; founder-promoter D Lakshmipathy, Chairman & MD; promoter group ~18.4%), mirroring the structure and '
            'methodology of the companion Northern Arc, Manappuram, Sundaram Finance, Muthoot Finance, Bajaj Finance, '
            'Cholamandalam, PNB Housing, India Shelter, Aadhar Housing, Aptus and Aavas models. Built from the FY2022-FY2026 '
            'Annual Reports (standalone Ind-AS + RBI disclosure notes), the Q1FY26-Q1FY27 investor PPTs and the Q1FY27 '
            'earnings-call transcript / summary - all local source PDFs. See FIVESTAR_Financial_Data_Extract.md for full '
            'sourcing. Five-Star reports natively in Rs LAKHS; every tab here is Rs Crore (Ratios tab: Rs Million) after a '
            '/100 restatement. STANDALONE is the SOLE basis (no subsidiary / associate / JV; Ind AS 110 N/A). FY27E-30E '
            'drivers are calibrated to the Q1FY27-call guidance + FY23A-26A ratio history.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR2026 + Q1FY27 PPT / call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 48
guid = {
 7:  ('Business', 'Non-deposit-taking NBFC-ICC (RBI Reg. B-07.00286). Secured small business / micro-LAP loans (ATS ~Rs '
      '3-5 lakh, ~40-45% LTV on self-occupied residential property) to self-employed, informal-income customers. 844 '
      'branches (856 Q1FY27) across ~11 states, southern-India concentrated (AP ~36% / TN ~28% / TG ~19% of gross loans); '
      'branch adds now mostly Maharashtra. ~5.0 lakh active loan accounts. ~2 decades of proprietary underwriting. '
      'Listed Nov-2022.'),
 8:  ('Credit Rating', 'ICRA AA (Stable) / CARE AA (Positive) / India Ratings AA (Positive) long-term; CARE A1+ '
      'short-term. Rating ladder BB+ (2012) -> A+ (2021) -> AA (2023).'),
 9:  ('AUM', 'Gross AUM Rs 13,224.6 Cr FY26A (+11.3% YoY; AUM == gross on-book loan portfolio - negligible off-book). '
      'On-book net advances Rs 12,984.8 Cr. FY22A-26A AUM CAGR ~27%. Q1FY27 AUM Rs 13,721.8 Cr (+10% YoY, +4% QoQ). '
      'Guidance: FY27 AUM growth ~20%; disbursement ~Rs 6,800 Cr.'),
 10: ('Q1FY27 momentum', 'PAT Rs 271.4 Cr (+2% YoY); AUM Rs 13,722 Cr (+10% YoY); disbursement Rs 1,496 Cr (+23% QoQ, '
      '+16% YoY - "historical best"); NII +10% YoY; NIM 19.97%; spread 13.66% (+3 bps QoQ); RoAA 8.11%; RoE 14.46%. '
      '1+DPD 16.70% (-60 bps QoQ), 30+DPD 12.38% (-31 bps QoQ), GNPA 3.46%, NNPA 2.10%. Net worth ~Rs 7,653 Cr.'),
 11: ('Asset Quality', 'GNPA 3.37% FY26A (1.79% FY25A; 1.36% FY23A) - the FY26 spike is THE story: micro-LAP stress after '
      'the ~200 bps Oct-2024 lending-rate cut + MFI-sector customer-overlap deleveraging. NNPA 2.00% FY26A. PCR - Stage 3 '
      '41.4% (structurally low by design - 100% mortgage-secured at ~40-45% LTV; FELL from 51.3% as the pool doubled). '
      'Credit cost 1.75% FY26A (0.80% FY25A); FY26 write-offs Rs 154.8 Cr. No gold / no LAS. Q1FY27 already improving.'),
 12: ('Profitability (FY26A)', 'Standalone PAT Rs 1,098.75 Cr (+2.5% YoY - FLAT despite +11% AUM, as loan losses '
      'tripled). Company NIM 19.86%; RoAA 8.68% (deck, on avg AUM); RoE 16.06% (down from 18.68% FY25A). Total '
      'cost-to-income 41.82% (35.05% FY25A - the credit-cost jump). PPOP Rs 1,679.1 Cr (+10.5% YoY - the operating '
      'engine is intact; the hit was entirely below PPOP).'),
 13: ('Capital', 'Standalone CRAR 51.89% Mar-26 (Tier I 51.89%; Tier II 0.00% - NO sub / perpetual debt ever) vs 15% RBI '
      'minimum. Gross D/E just 1.11x FY26A / 1.03x Q1FY27. NO equity raised since the Nov-2022 IPO. A very large '
      're-levering runway - management guides Gross D/E toward ~2.0x over 6-8 quarters.'),
 14: ('Dividend', 'MAIDEN dividend Rs 2.00/sh (200% of Re 1 FV) declared for FY25A and again FY26A (~5.4% payout); NIL '
      'FY22A-FY24A. Modelled DPS Rs 2.50 -> 4.00 FY27E-30E, payout held a modest ~6-9% - retention funds the re-levering.'),
 15: ('Group / Promoter', 'Founder-promoter D Lakshmipathy (Chairman & MD). Promoter & Promoter Group ~18.4%; Foreign '
      'Corporates / FPI ~43%; Mutual Funds ~18%; management holds ~2%. Erstwhile PE backers (TPG, Sequoia, Matrix, '
      'Norwest, KKR) largely exited post-IPO. NO subsidiary / associate / JV - standalone == the whole entity.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Net Total Income (Rs Cr)', 'PL', 23), 20: ('PPOP (Rs Cr)', 'PL', 34),
          21: ('PAT (Rs Cr)', 'PL', 51),
          22: ('Net Worth (Rs Cr)', 'BS', 7), 23: ('Total Assets (Rs Cr)', 'BS', 25),
          24: ('Net Advances (Rs Cr)', 'BS', 20)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 25, 'Gross AUM (Rs Cr)')
label(ws, 26, 'ROAE / RoE (%)')
label(ws, 27, 'ROAA / RoA (%, on avg total assets)')
label(ws, 28, 'NTI / Average Total Assets (%)')
label(ws, 29, 'Gross Stage 3 / GNPA (%)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'EPS (Rs)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D'], [6914.8, 9640.6, 11877.0]):
    put(ws, f'{c}25', v, numfmt=NUMFMT0)
for c in ALLC:
    if c == 'E':
        put(ws, f'{c}25', "='Disbursement-AUM'!B7", 'formula')
    elif c in FCST:
        put(ws, f'{c}25', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula')
    put(ws, f'{c}26', f'=+Ratios!{c}95', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=+Ratios!{c}94', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=+Ratios!{c}70', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f"=+'Asset Quality'!{c}6", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Capital Adequacy'!{c}24", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=+Ratios!{c}87', 'formula', bold=True)

section(ws, 33, '3. Tab Map')
tabmap = {
 34: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table '
      '(enter CMP), Du Pont, FY27 guidance reference block.'),
 35: ('Segment Profile', 'Five-Star reports ONE Ind AS 108 segment - product/borrower mix memo, blended-yield build and '
      'two-instrument cost-of-funds build (the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E), '
      'company operating-parameter table, subsidiary snapshot (none).'),
 36: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited (every line hardcoded; computed-vs-reported memo rows) + '
      'FY27E-30E forecast. NO exceptional items. Model PPOP ties exactly to the company-deck PPOP.'),
 37: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year) + '
      'borrowing-mix / market-reference memos. Ties line-for-line to reported Total Assets.'),
 38: ('Disbursement-AUM', 'Gross AUM build (= gross on-book loan portfolio; negligible off-book), franchise & volume '
      'metrics, 10-year annual history. Feeds the ~20%-AUM-growth guidance check.'),
 39: ('Quarterly', 'Q1FY26-Q1FY27 quarterly trend, company investor-deck presentation basis (grosses interest income, '
      'books recoveries in other income - will NOT foot to the statutory PL tab).'),
 40: ('Asset Quality', 'GNPA/NNPA/PCR build off BS Loans; FY24A-26A Ind-AS Stage 1/2/3 table; NPA movement memo. The '
      'FY26 credit-cost spike is documented here.'),
 41: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR - FULLY DISCLOSED absolutes (not derived). Model reproduces the '
      'reported CRAR to the bp; forecast Tier I = prior + PAT - Dividend, CRAR falls to the mid-30s% as the balance sheet '
      're-levers.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 44, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone actuals (every P&L '
             'line, restated from Rs Lakhs); every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 '
             'for all forecast years; the Capital Adequacy tab reproduces the reported CRAR to the basis point. Every '
             'FY27E-FY30E driver is calibrated to the explicit Q1FY27 guidance and Five-Star\'s own FY23A-26A ratio '
             'history. KEY JUDGEMENT FLAGS: (1) The FORECAST RoE (~16% FY26A -> ~15% FY27E-30E, i.e. broadly HELD) is driven almost '
             'entirely by RE-LEVERING - borrowings / net advances 0.63x -> 1.00x, Gross D/E toward ~2.0x per management '
             'guidance - NOT by margin (blended yield compresses, credit cost normalises). If Five-Star gears up more '
             'slowly, RoE stays ~14-15% and CRAR stays >40%. BS row 50 is the scenario lever. (2) The FY26 credit-cost '
             'spike (GNPA 1.79% -> 3.37%, PAT flat) is assumed to normalise (GNPA <3% FY27 per guidance, credit cost 1.8% '
             '-> 1.2% by FY30E); a slower clean-up is the main downside. (3) PCR - Stage 3 is structurally ~41-54% (LOW by '
             'design - 100% mortgage-secured); not a provisioning gap. (4) FY24A stage-1/2 gross split is an estimate '
             '(AR2024 tables render rotated). (5) The investor-deck P&L (Quarterly tab) grosses interest income and books '
             'recoveries in other income - it will not foot to the statutory PL tab. (6) DPS held to a ~6-9% payout - a '
             'larger capital return would slow the re-levering / net-worth compounding. Open once in real Excel to confirm '
             'a clean recalculation before external use.')

###############################################################################
# order & save
###############################################################################
ORDER = ['Executive Summary', 'Ratios', 'Segment Profile', 'PL', 'BS',
         'Disbursement-AUM', 'Quarterly', 'Asset Quality', 'Capital Adequacy']
wb._sheets = [wb[name] for name in ORDER]
wb.active = 0
wb.save(OUTFILE)
print("saved:", OUTFILE)
print("sheets:", wb.sheetnames)
