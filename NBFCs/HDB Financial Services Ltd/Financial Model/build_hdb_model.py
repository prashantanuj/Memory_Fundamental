# -*- coding: utf-8 -*-
"""
Builds "HDB Financial Services - Financial Model.xlsx"

Mirrors the 9-tab house pattern (Executive Summary, Ratios, Segment Profile, PL, BS,
Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy) used for the Northern Arc,
Manappuram, Bajaj Finance, Tata Capital, Five-Star ... models, adapted to HDB Financial
Services Ltd's STANDALONE disclosure set.

HDB: ~74% owned by HDFC Bank (promoter group 74.1% Sep-26); RBI-classified NBFC-UL (Upper
Layer); NON-deposit-taking; CRISIL/CARE AAA. Three lending verticals (Enterprise Lending,
Asset Finance, Consumer Finance) + a captive BPO services arm serving HDFC Bank (reported
in the P&L as "Sale of services"). IPO Jul-2025: Rs 12,500 Cr = fresh Rs 2,500 Cr + OFS
Rs 10,000 Cr at Rs 740/sh; FV Rs 10, no split/bonus.

Real data: HDB_Financial_Data_Extract.md (this folder), from the FY2023-FY2026 Annual Reports
(standalone Ind-AS statements + RBI disclosure notes), the Q1FY26-Q2FY27 investor PPTs and
the Q1FY26-Q2FY27 result filings - all local source PDFs.

All tabs are Rs Crore EXCEPT 'Ratios' which is Rs Million (= Cr x 10). HDB reports natively
in Rs Crore. STANDALONE is the sole basis: HDB has NO subsidiary / associate / JV (AR2026
Directors' Report) and the AR2025 'consolidated' statements are identical to standalone.

FY23A-FY26A audited actuals (hardcoded) + FY27E-FY30E forecast (driven); FY22A opening
balances hardcoded for the FY23A averages. The script rebuilds the whole workbook on every
run; a CMP typed into Ratios!B3 is read back and carried forward.

KEY COMPANY-SPECIFIC POINTS (see the data-extract .md):
 * "Sale of services" (Rs 1,224 Cr FY26) is the BPO arm (collections/back-office for HDFC
   Bank) - pass-through revenue with a thin net margin (Net BPO income Rs 81 Cr FY26). It
   is part of statutory NTI/opex, but the investor deck's "Lending" P&L strips it out; PL
   rows 32-35 reconcile the two (model lending PPOP ties to deck PPOP).
 * New Labour Codes provision Rs 61 Cr (Rs 56 Cr lending) sits INSIDE FY26 employee cost
   (Q3FY26) - no separate exceptional line.
 * Large write-offs every year (net of recovery Rs 1,842 / 1,217 / 2,076 / 2,532 Cr FY23-26):
   credit cost is a gross-flow story; GNPA 2.73% -> 1.90% -> 2.26% -> 2.44%.
 * Capital adequacy: only % disclosed. Absolutes DERIVED: Tier I = closing perpetual debt /
   disclosed "PDI as % of Tier I"; RWA = Tier I / Tier-I%. CRAR 21.4% Mar-26 (post IPO).
 * Asset Quality uses TRUE gross advances (BS loans + total ECL), unlike the net-proxy
   used in smaller-ECL models, because HDB's ECL is ~3.3% of the book.
 * No management guidance in the local sources (no concall transcript): FY27E-30E drivers
   are calibrated to the H1FY27 run-rate and FY23-26 ratio history. Flagged on Ratios.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "HDB Financial Services - Financial Model.xlsx"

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

# FY22A opening constants (Rs Cr) - AR2023 standalone BS p112 / stage note AR2024
FY22_LOAN = 57162.45
FY22_GROSS = 61326.32
FY22_DS = 25332.31
FY22_BO = 19501.72
FY22_SUB = 4139.05
FY22_BORTOT = FY22_DS + FY22_BO + FY22_SUB      # 48,973.08
FY22_TA = 62025.94
FY22_NW = 9539.73

###############################################################################
# historical data (Rs Cr, audited standalone)
###############################################################################
hist_ii    = [8927.78, 11156.72, 13835.79, 15788.29]
hist_fc    = [3511.92, 4864.32, 6390.15, 6820.15]
hist_sos   = [2633.93, 1949.55, 1216.66, 1223.91]     # sale of services = BPO
hist_ofc   = [756.41, 953.11, 1192.45, 1366.26]       # other financial charges
hist_fv    = [84.76, 111.74, 55.38, 51.21]            # net gain FV changes + derecognition
hist_emp   = [4057.57, 3850.75, 3619.57, 3913.61]
hist_dep   = [111.84, 145.14, 194.42, 209.27]
hist_oe    = [763.75, 938.85, 1055.29, 1285.58]
hist_bpo_net = [141.0, 158.0, 71.0, 81.0]             # deck "Net BPO income"
hist_ppop_deck = [3817.0, 4214.0, 4970.0, 6120.0]     # deck lending PPOP (NTI lending - opex lending)
hist_imp   = [1330.40, 1067.39, 2113.05, 2814.78]
hist_ct    = [621.30, 770.67, 679.08, 903.42]         # current tax (FY25/26 net of earlier-year credit)
hist_dt    = [46.75, 73.16, 72.80, -60.97]
hist_pbt_rep = [2627.40, 3304.67, 2927.80, 3386.28]
hist_pat   = [1959.35, 2460.84, 2175.92, 2543.83]
hist_oci   = [10.56, -36.40, -47.88, 3.38]
hist_dps   = [2.00, 3.00, 3.00, 4.00]
hist_eps_rep = [24.78, 31.08, 27.40, 30.97]

hist_esc = [791.40, 793.08, 795.78, 830.33]
hist_oeq = [10645.57, 12949.63, 15023.97, 19833.72]
hist_ds  = [27096.41, 34851.12, 41373.09, 32358.95]
hist_bo  = [24227.80, 33831.38, 42077.33, 59895.20]
hist_sub = [3541.10, 5648.17, 6231.94, 6975.90]
hist_loan = [66382.67, 86721.26, 103343.04, 114689.55]
hist_inv  = [1243.25, 3380.33, 2060.13, 3747.66]
hist_fa   = [387.05, 511.19, 735.09, 773.49]
hist_cash = [395.90, 647.85, 950.46, 1246.12]
rep_ta = [70050.39, 92556.51, 108663.29, 123651.48]
hist_oa = [round(rep_ta[i] - hist_loan[i] - hist_inv[i] - hist_fa[i] - hist_cash[i], 2) for i in range(4)]
hist_olp = [round(rep_ta[i] - (hist_esc[i] + hist_oeq[i]) - (hist_ds[i] + hist_bo[i] + hist_sub[i]), 2) for i in range(4)]

# stage tables (gross carrying, ECL) AR2024 p183 / AR2026 p285-286
s1g = [66793.02, 87218.17, 102734.94, 113823.33]
s2g = [1322.83, 1287.94, 1728.93, 1774.50]
s3g = [1914.85, 1711.82, 2413.71, 2895.52]
s1p = [2028.93, 1974.39, 1788.05, 1836.54]
s2p = [372.50, 378.45, 395.91, 359.27]
s3p = [1246.60, 1143.83, 1350.58, 1607.99]
gross_tot = [sum(x) for x in zip(s1g, s2g, s3g)]
ecl_tot = [sum(x) for x in zip(s1p, s2p, s3p)]

# capital adequacy (disclosed %, derived absolutes)
pdi_close = [650.0, 1000.0, 1500.0, 1500.0]
pdi_pct   = [0.0628, 0.0806, 0.1006, 0.0774]
tier1_pct = [0.1591, 0.1412, 0.1467, 0.1706]
tier2_pct = [0.0414, 0.0513, 0.0455, 0.0434]
crar_rep  = [0.2005, 0.1925, 0.1922, 0.2140]
t1_abs  = [round(pdi_close[i] / pdi_pct[i], 2) for i in range(4)]
rwa_abs = [round(t1_abs[i] / tier1_pct[i], 2) for i in range(4)]
t2_abs  = [round(tier2_pct[i] * rwa_abs[i], 2) for i in range(4)]

# calibrated yield / cost of funds (hist)
loan_prev = [FY22_LOAN] + hist_loan[:3]
yld_hist = [hist_ii[i] / ((loan_prev[i] + hist_loan[i]) / 2) for i in range(4)]
ds_prev = [FY22_DS] + hist_ds[:3]
bo_prev = [FY22_BO] + hist_bo[:3]
sub_prev = [FY22_SUB] + hist_sub[:3]
cof_ds_h = [0.0720, 0.0790, 0.0800, 0.0760]
cof_sub_h = [0.0820, 0.0830, 0.0840, 0.0830]
cof_bo_h = []
for i in range(4):
    avg_ds = (ds_prev[i] + hist_ds[i]) / 2
    avg_bo = (bo_prev[i] + hist_bo[i]) / 2
    avg_sub = (sub_prev[i] + hist_sub[i]) / 2
    cof_bo_h.append((hist_fc[i] - cof_ds_h[i] * avg_ds - cof_sub_h[i] * avg_sub) / avg_bo)

###############################################################################
# PL sheet
###############################################################################
ws = new_sheet('PL')
set_title(ws, 'PROFIT & LOSS ACCOUNT - STANDALONE, IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS (HDB reports in Rs Crore; no subsidiary so standalone == whole entity). FY26A/FY25A from AR2026 '
            'p228 (FY25 comparatives as re-presented); FY24A from AR2025 p147; FY23A from AR2024 p131. Every revenue / expense LINE is a hardcoded '
            'audited figure; NII, NTI, PPOP, PBT, tax, PAT are computed and tie to reported (PBT memo row 44, PAT memo row 52). "Sale of '
            'services" (row 13) is the BPO arm serving HDFC Bank - a pass-through line whose costs sit inside employee benefits; rows '
            '32-35 strip it out to reconcile to the investor-deck "Lending" PPOP. FY25A/FY26A current tax is net of the earlier-year '
            'credit (Rs 60.11 / 26.68 Cr). FY26A employee cost includes Rs 61 Cr New-Labour-Codes provision (no separate exceptional).')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income (loans + deposits + investments, amortised cost)')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Sale of Services (BPO: collections / back-office for HDFC Bank)')
label(ws, 14, 'Sale of Services Growth (%, YoY)')
label(ws, 15, 'Other Financial Charges (fee, penal, foreclosure, insurance & distribution income)')
label(ws, 16, 'Other Financial Charges Growth (%, YoY)')
label(ws, 17, 'Net Gain on FV Changes + Derecognition (treasury / DA)')
label(ws, 18, 'Total Non-Interest & Other Income', bold=True)
label(ws, 19, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 21, 'Net Total Income (NTI = NII + Non-Interest & Other Income)', bold=True)
label(ws, 22, 'Net Total Income Growth (%, YoY)')

section(ws, 24, '3. Operating Expenses')
label(ws, 25, 'Employee Benefits Expense (lending + BPO)')
label(ws, 26, 'Depreciation, Amortisation & ROU Depreciation')
label(ws, 27, 'Other Expenses')
label(ws, 28, 'Total Operating Expenditure', bold=True)
label(ws, 29, 'Operating Expenditure Growth (%, YoY)')
label(ws, 30, 'Cost to Net Total Income (%) = Opex / NTI (statutory, incl. BPO pass-through)')

label(ws, 32, 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', bold=True)
label(ws, 33, 'Net BPO Income (BPO revenue - BPO costs; thin margin)')
label(ws, 34, 'Lending PPOP (= PPOP - Net BPO Income) - comparable to deck')
label(ws, 35, 'Memo: Lending PPOP as presented in company investor deck')
label(ws, 36, 'PPOP Growth (%, YoY)')

label(ws, 38, 'Impairment on Financial Instruments (Net; credit cost)')
label(ws, 39, 'Impairment Growth (%, YoY)')
label(ws, 40, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 42, 'Profit Before Tax (PBT = PPOP - Impairment)', bold=True)
label(ws, 43, 'PBT Growth (%, YoY)')
label(ws, 44, 'Memo: Profit Before Tax as reported (audited)')

section(ws, 45, 'Tax')
label(ws, 46, 'Current Tax (net of earlier-year credit)')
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
label(ws, 60, 'Dividend Per Share (Rs, FV Rs 10; interim + final for the year)')
label(ws, 61, 'Equity Dividend for the Year (Rs Cr, = DPS x period-end shares)')
label(ws, 62, 'Payout Ratio (%, of PAT)')

section(ws, 64, 'Per-Share Data (linked from BS)')
label(ws, 65, 'Period-end Shares Outstanding (Cr, FV Rs 10)')
label(ws, 66, 'EPS (Rs) - reported basic (FY23A-26A) / PAT / period-end shares (FY27E+)', bold=True)
label(ws, 67, 'EPS as reported - basic (Rs; weighted-average shares)')
label(ws, 68, 'Memo: EPS = PAT / period-end shares (all years)')

for c, v in zip(HIST, hist_ii):  put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):  put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_sos): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_ofc): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_fv):  put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_emp): put(ws, f'{c}25', v)
for c, v in zip(HIST, hist_dep): put(ws, f'{c}26', v)
for c, v in zip(HIST, hist_oe):  put(ws, f'{c}27', v)
for c, v in zip(HIST, hist_bpo_net): put(ws, f'{c}33', v)
for c, v in zip(HIST, hist_ppop_deck): put(ws, f'{c}35', v, 'formula')
for c, v in zip(HIST, hist_imp): put(ws, f'{c}38', v)
for c, v in zip(HIST, hist_ct):  put(ws, f'{c}46', v)
for c, v in zip(HIST, hist_dt):  put(ws, f'{c}47', v)
for c, v in zip(HIST, hist_pbt_rep): put(ws, f'{c}44', v, 'formula')
for c, v in zip(HIST, hist_pat): put(ws, f'{c}52', v, 'formula')
for c, v in zip(HIST, hist_oci): put(ws, f'{c}56', v)
for c, v in zip(HIST, hist_dps): put(ws, f'{c}60', v)
for c, v in zip(HIST, hist_eps_rep): put(ws, f'{c}67', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}18', f'={c}13+{c}15+{c}17', 'formula', bold=True)
    put(ws, f'{c}21', f'={c}9+{c}18', 'formula', bold=True)
    put(ws, f'{c}28', f'={c}25+{c}26+{c}27', 'formula', bold=True)
    put(ws, f'{c}30', f'=IFERROR({c}28/{c}21,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'={c}21-{c}28', 'formula', bold=True)
    put(ws, f'{c}34', f'={c}32-{c}33', 'formula')
    if c == 'B':
        put(ws, f'{c}40', f"=IFERROR({c}38/AVERAGE({FY22_GROSS},'Asset Quality'!{c}5),\"n/m\")", 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}40', f"=IFERROR({c}38/AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5),\"n/m\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}42', f'={c}32-{c}38', 'formula', bold=True)
    put(ws, f'{c}48', f'={c}46+{c}47', 'formula', bold=True)
    put(ws, f'{c}49', f'=IFERROR({c}48/{c}42,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}51', f'={c}42-{c}48', 'formula', bold=True)
    put(ws, f'{c}57', f'={c}51+{c}56', 'formula', bold=True)
    put(ws, f'{c}61', f'={c}60*BS!{c}10', 'formula')
    put(ws, f'{c}62', f'=IFERROR({c}61/{c}51,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}65', f'=+BS!{c}10', 'formula')
    put(ws, f'{c}68', f'={c}51/{c}65', 'formula')
    for r, src in [(6, 5), (8, 7), (10, 9), (19, 18), (22, 21), (29, 28), (36, 32), (39, 38), (43, 42), (53, 51)]:
        put(ws, f'{c}{r}', f'=IFERROR({c}{src}/{p}{src}-1,"n/m")', 'formula', numfmt=PCTFMT)
for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/{p}15-1,"n/a")', 'formula', numfmt=PCTFMT)
for c in HIST:
    put(ws, f'{c}66', f'=+{c}67', 'formula', bold=True)
for c in FCST:
    put(ws, f'{c}66', f'={c}51/{c}65', 'formula', bold=True)

note(ws, 70, 'FY27E-FY30E: Interest Income (row 5) and Finance Costs (row 7) come from the Segment Profile tab\'s blended-yield and '
             'three-instrument cost-of-funds builds (calibrated to ~100% of audited FY23A-26A). Other financial charges grow off row 73; '
             'sale-of-services (BPO) off row 75 with a net-margin driver (row 76); FV gain held flat in absolute. Operating cost = LENDING '
             'opex (lending cost-to-income target, row 77, x lending NTI) + BPO costs (BPO revenue - net BPO income); employee line is the '
             'residual after depreciation (row 81 x prior fixed assets) and other expenses (row 82 x lending NTI). Credit cost (row 38) = '
             'rate (row 78) x average gross advances (Asset Quality). Tax ~25.2%. DPS Rs 5.00 -> 7.25 (FY27 interim Rs 2.00 already declared '
             '14-Oct-2026).')

section(ws, 72, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 73, 'Other Financial Charges Growth (%, YoY)')
label(ws, 74, 'Net Gain on FV Changes + Derecognition (Rs Cr, absolute)')
label(ws, 75, 'Sale of Services (BPO) Growth (%, YoY)')
label(ws, 76, 'Net BPO Margin (% of Sale of Services)')
label(ws, 77, 'Lending Cost-to-Income (%) = Lending Opex / Lending NTI  [hist = computed]')
label(ws, 78, 'Credit Cost (%, of Average Gross Advances)')
label(ws, 79, 'Effective Tax Rate (%, of PBT)')
label(ws, 80, 'Dividend Per Share (Rs)')
label(ws, 81, 'Depreciation (% of PRIOR-year Fixed Assets)')
label(ws, 82, 'Other Expenses (% of Lending NTI)')
label(ws, 83, 'Lending NTI (Rs Cr) = NTI - Sale of Services', bold=True)
label(ws, 84, 'Lending Opex (Rs Cr) [hist = total opex - BPO costs]')
label(ws, 85, 'BPO Costs (Rs Cr) = Sale of Services - Net BPO Income')

ofc_g    = [0.14, 0.14, 0.14, 0.13]
fv_abs   = [55.00, 55.00, 58.00, 58.00]
sos_g    = [0.02, 0.03, 0.03, 0.03]
bpo_m    = [0.068, 0.068, 0.068, 0.068]
cti_l    = [0.3980, 0.3880, 0.3800, 0.3750]
cc_rate  = [0.0235, 0.0210, 0.0195, 0.0185]
tax_rate = [0.2520, 0.2520, 0.2520, 0.2520]
dps_f    = [5.00, 5.75, 6.50, 7.25]
dep_r    = [0.27, 0.27, 0.27, 0.27]
oe_r     = [0.1240, 0.1240, 0.1240, 0.1240]
for c, v in zip(FCST, ofc_g):    put(ws, f'{c}73', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_abs):   put(ws, f'{c}74', v)
for c, v in zip(FCST, sos_g):    put(ws, f'{c}75', v, numfmt=PCTFMT)
for c, v in zip(FCST, bpo_m):    put(ws, f'{c}76', v, numfmt=PCTFMT)
for c, v in zip(FCST, cti_l):    put(ws, f'{c}77', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, dps_f):    put(ws, f'{c}80', v)
for c, v in zip(FCST, dep_r):    put(ws, f'{c}81', v, numfmt=PCTFMT)
for c, v in zip(FCST, oe_r):     put(ws, f'{c}82', v, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}83', f'={c}21-{c}13', 'formula', bold=True)
    if c in HIST:
        put(ws, f'{c}85', f'={c}13-{c}33', 'formula')
        put(ws, f'{c}84', f'={c}28-{c}85', 'formula')
        put(ws, f'{c}77', f'={c}84/{c}83', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}76', f'={c}33/{c}13', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}78', f'=+{c}40', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}79', f'=+{c}49', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}80', f'=+{c}60', 'formula')
        if c != 'B':
            put(ws, f'{c}81', f'={c}26/BS!{p}22', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}82', f'={c}27/{c}83', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}85', f'={c}13-{c}33', 'formula')
        put(ws, f'{c}84', f'={c}77*{c}83', 'formula')

note(ws, 87, 'Drivers calibrated to the H1FY27 run-rate (Q1+Q2FY27 PAT Rs 1,565 Cr, +36% YoY; lending cost-to-income 39.9% / 39.3%; '
             'annualised credit cost 2.32% / 2.37%; NIM 8.35% / 8.23%) and the FY23A-26A ratio history. NO explicit management guidance is '
             'available in the local sources (investor PPTs carry no outlook slide; no concall transcript) - FY27E-30E are analyst '
             'assumptions. Lending cost-to-income 41.1% FY26A -> 39.8% FY27E -> 37.5% FY30E (operating leverage from a flat branch base, '
             'AI / Shikhar productivity programme). Credit cost 2.50% FY26A -> 2.35% FY27E -> 1.85% FY30E: still above the 1.3% FY24 trough '
             '(through-cycle for a ~26% unsecured book is ~1.8-2.0%). Net BPO margin held ~6.8%. DPS Rs 5.00 -> 7.25 (payout ~12-13%, in '
             'line with FY26A 13.1%).')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS. FY26A/FY25A from AR2026 p227 (FY25 comparatives as re-presented: debt securities 41,373 vs 39,465 '
            'in AR2025); FY24A from AR2025 p146; FY23A from AR2024 p130; FY22A opening (FY23A averages) from AR2023 p112. Every historical '
            'column ties EXACTLY to reported Total Assets (Rs 70,050.39 / 92,556.51 / 108,663.29 / 123,651.48 Cr FY23A-26A). FY27E-30E: '
            'Cash & Bank (row 24) is the balancing item - CHECK (row 30) = exactly 0.00. HDB is NON-deposit-taking: funding = NCD / CP '
            '(Debt Securities) + bank TL / WCDL / ECB / securitisation (Borrowings-other) + Subordinated liabilities (Tier II bonds + '
            'Rs 1,500 Cr perpetual debt).')

section(ws, 4, 'Liabilities & Equity')
label(ws, 5, 'Equity Share Capital (FV Rs 10)')
label(ws, 6, 'Other Equity (Reserves & Surplus incl. securities premium, 45-IC reserve, ESOP, OCI)')
label(ws, 7, 'Net Worth (accounting)', bold=True)
label(ws, 9, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV) - drives BVPS/EPS')
label(ws, 10, 'Period-end Shares Outstanding (Cr) [alias for PL link]')
label(ws, 11, 'Debt Securities (NCDs + Commercial Paper)')
label(ws, 12, 'Borrowings Other than Debt Securities (bank TL / WCDL + ECB + securitisation)')
label(ws, 13, 'Subordinated Liabilities (Tier II bonds + perpetual debt)')
label(ws, 14, 'Lease Liabilities (inside Other Financial Liabilities; kept 0 here)')
label(ws, 15, 'Total Borrowings', bold=True)
label(ws, 16, 'Other Liabilities & Provisions (trade payables + derivative liab + other fin. liab + provisions + tax + non-fin.)')
label(ws, 17, 'Total Liabilities & Equity', bold=True)
for c, v in zip(HIST, hist_esc): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_oeq): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_ds):  put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_bo):  put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_sub): put(ws, f'{c}13', v)
for c in HIST: put(ws, f'{c}14', 0.0)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}9', f'={c}5/$B$52', 'formula')
    put(ws, f'{c}10', f'={c}9', 'formula')
    put(ws, f'{c}15', f'={c}11+{c}12+{c}13+{c}14', 'formula', bold=True)
    put(ws, f'{c}17', f'={c}7+{c}15+{c}16', 'formula', bold=True)

section(ws, 19, 'Assets')
label(ws, 20, 'Loans (Net Advances, net of ECL)')
label(ws, 21, 'Investments (G-secs / T-bills / MF; amortised cost & FVTPL)')
label(ws, 22, 'Fixed Assets (PPE + ROU + Intangibles)')
label(ws, 23, 'Other Assets (bank bal. other + derivatives + trade rec. + other fin. + tax + DTA + non-fin.)')
label(ws, 24, 'Cash & Cash Equivalents (balancing item)')
label(ws, 25, 'Total Assets', bold=True)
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
for c, v in zip(HIST, rep_ta): put(ws, f'{c}28', v, 'formula')
for c in ALLC:
    put(ws, f'{c}27', f'={c}20+{c}21', 'formula')
    put(ws, f'{c}30', f'={c}25-{c}17', 'check', numfmt=NUMFMT0)
note(ws, 31, '"Other Assets" (row 23) FY26A Rs 3,195 Cr includes Rs 1,337 Cr of derivative MTM (cross-currency swaps hedging the ECB book; '
             'Rs 108 Cr FY25A) and Rs 943 Cr deferred-tax asset (a legacy of the FY21-22 COVID credit-cost). FY26A investments jumped to Rs 3,748 '
             'Cr (IPO primary proceeds Rs 2,500 Cr parked in liquidity). "Other Liabilities" FY24A 4,483 / FY23A 3,748 include the larger '
             'pre-reclass other-financial-liabilities (securitisation / DA collections payable). FY27E-30E: Cash is the balancing plug.')

section(ws, 33, 'Memo: Borrowing Mix (%, of total borrowings) [Q4FY26 / Q2FY27 PPT Liability Franchise]')
label(ws, 34, 'Term Loans & Working-Capital Demand Loans %')
label(ws, 35, 'Non-Convertible Debentures %')
label(ws, 36, 'External Commercial Borrowings (ECB) %')
label(ws, 37, 'Securitisation %')
label(ws, 38, 'Subordinated + Perpetual debt %')
label(ws, 39, 'Commercial Paper %')
mix_mar26 = [0.447, 0.306, 0.125, 0.031, 0.071, 0.020]
mix_sep26 = [0.434, 0.285, 0.121, 0.057, 0.065, 0.039]
for r, v in zip(range(34, 40), mix_mar26): put(ws, f'E{r}', v, numfmt=PCTFMT)
ws['F33'] = 'Sep-26A'; ws['F33'].font = f_yearhdr(); ws['F33'].fill = fill_hdr; ws['F33'].alignment = Alignment(horizontal='center')
ws['E33'] = 'Mar-26A'; ws['E33'].font = f_yearhdr(); ws['E33'].fill = fill_hdr; ws['E33'].alignment = Alignment(horizontal='center')
for r, v in zip(range(34, 40), mix_sep26): put(ws, f'F{r}', v, numfmt=PCTFMT)
note(ws, 40, 'Mix is a reference (PPT pie-chart data; Perpetual 1.6% + Sub debt 5.5% = 7.1% Mar-26). Mix is moving AWAY from NCDs (39% Jun-25 -> 29% '
             'Jun-26) toward bank term loans / ECB / securitisation as bank lines repriced to repo-linked rates after the 2025 rate cuts. '
             'Cost of borrowing (quarterly annualised) 7.57% Jun-25 -> 6.93% Mar-26 -> 7.04% Sep-26. CRISIL AAA / CARE AAA (stable), A1+. '
             'Debt/equity 6.0x Mar-25 -> 5.0x Mar-26 -> 4.9x Sep-26 (IPO primary equity).')

section(ws, 42, 'Memo: Market Reference')
label(ws, 43, 'BSE / NSE Scrip Code')
label(ws, 44, 'FV per share (Rs)')
label(ws, 45, 'Promoter / Shareholding (Sep-2026)')
label(ws, 46, 'Regulator')
label(ws, 47, 'Credit Rating')
ws['E43'] = 'BSE 544429 / NSE HDBFS'; ws['E43'].font = f_input()
ws['E44'] = 'Rs 10'; ws['E44'].font = f_input()
ws['E45'] = 'Promoter Group (HDFC Bank) 74.1%; Institutional investors 16.0%; Retail & others 9.9%'; ws['E45'].font = f_input()
ws['E46'] = 'RBI - systemically important NBFC, classified Upper Layer (NBFC-UL) 16-Jan-2025 (hence the Jul-2025 IPO). Non-deposit-taking.'; ws['E46'].font = f_input()
ws['E47'] = 'CRISIL AAA/Stable; CARE AAA/Stable (long-term); A1+ (short-term)'; ws['E47'].font = f_input()
note(ws, 48, 'Ratios!B3 carries a manually-entered CMP (preserved across rebuilds). Default = IPO issue price Rs 740 (listed 2-Jul-2025) as a '
             'placeholder - replace with a live quote. IPO: 16.89 Cr shares = fresh 3.38 Cr (Rs 2,500 Cr) + OFS 13.51 Cr (Rs 10,000 Cr) by '
             'HDFC Bank and other holders; share capital Rs 795.78 Cr -> Rs 830.33 Cr (83.03 Cr shares).')

section(ws, 50, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 51, 'Net Advances (Loans) Growth Rate (%, YoY)')
label(ws, 52, 'Face Value (Rs)')
label(ws, 53, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 54, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 55, 'Investments (% of Total Borrowings)')
label(ws, 56, 'Other Assets (% of Net Advances)')
label(ws, 57, 'Fixed Assets Growth Rate (% p.a.)')
put(ws, 'B52', 10)
loan_g   = [0.125, 0.140, 0.150, 0.150]
bor_mult = [0.855, 0.855, 0.860, 0.860]
olp_pct  = [0.032, 0.032, 0.032, 0.032]
inv_pct  = [0.035, 0.034, 0.033, 0.032]
oa_pct   = [0.024, 0.022, 0.020, 0.020]
fa_g     = [0.10, 0.10, 0.10, 0.10]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}53', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}56', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}57', v, numfmt=PCTFMT)
for c in HIST:
    p = prev_col(c)
    if c != 'B':
        put(ws, f'{c}51', f'={c}20/{p}20-1', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}53', f'={c}15/{c}20', 'formula', numfmt=XRAT)
    put(ws, f'{c}54', f'={c}16/{c}20', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'={c}21/{c}15', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}56', f'={c}23/{c}20', 'formula', numfmt=PCTFMT)
    if c != 'B':
        put(ws, f'{c}57', f'={c}22/{p}22-1', 'formula', numfmt=PCTFMT)
note(ws, 59, 'Net Advances growth 12.5% FY27E (FY26A +11.0%; Sep-26 gross book +11.7% YoY, +2.2% QoQ; disbursements +18.7% YoY Q2FY27, '
             '+16.2% Q1) stepping up to 14-15% FY28E-30E as the New-Labour-Code / credit-cost clean-up ends and the Rs 20,664 Cr post-IPO '
             'equity base supports ~15% growth at constant leverage (borrowings / net advances held ~0.855-0.86x vs 0.865x FY26A, 0.868x '
             'FY25A, 0.826x FY23A). No explicit management AUM guidance in the local sources. Other Liabilities 3.2% of Net Advances (FY26A '
             '3.28%). Investments 3.5% -> 3.2% of borrowings (IPO liquidity normalises). Other Assets 2.4% -> 2.0% of Net Advances (FY26A 2.79% '
             'incl. Rs 1,337 Cr derivative MTM). Fixed assets +10%/yr. Equity share capital held flat (no raise; ESOP dilution not modelled). '
             'Cash & Bank is the balancing plug.')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'SEGMENT, YIELD & FUNDING PROFILE (HDB: Lending verticals + captive BPO; Ind AS 108 segments = Lending / BPO)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Lending Vertical Mix (Rs Cr gross loan book; Q4FY26 PPT p23-32) - FY25A / FY26A disclosed')
label(ws, 5, 'Enterprise Lending - Gross Loan Book (LAP, business loans, salaried PL, gold)')
label(ws, 6, 'Asset Finance - Gross Loan Book (CV, CE, tractor)')
label(ws, 7, 'Consumer Finance - Gross Loan Book (CD, auto, 2W, relationship PL, micro)')
label(ws, 8, 'Total Gross Loan Book (Rs Cr)', bold=True)
label(ws, 9, 'Enterprise Lending (% of book)')
label(ws, 10, 'Asset Finance (% of book)')
label(ws, 11, 'Consumer Finance (% of book)')
label(ws, 12, 'Gross Stage 3 - Enterprise Lending (Rs Cr)')
label(ws, 13, 'Gross Stage 3 - Asset Finance (Rs Cr)')
label(ws, 14, 'Gross Stage 3 - Consumer Finance (Rs Cr)')
label(ws, 15, 'Net Stage 3 - Enterprise / Asset Finance / Consumer (Rs Cr; see note)')
label(ws, 16, 'GNPA % - Enterprise Lending')
label(ws, 17, 'GNPA % - Asset Finance')
label(ws, 18, 'GNPA % - Consumer Finance')
label(ws, 19, 'PCR (Stage 3) - Enterprise / Asset Finance / Consumer (%)')
for c, a, b_, d in [('D', 42006, 40649, 24223), ('E', 44841, 44729, 28923)]:
    put(ws, f'{c}5', a, numfmt=NUMFMT0); put(ws, f'{c}6', b_, numfmt=NUMFMT0); put(ws, f'{c}7', d, numfmt=NUMFMT0)
    put(ws, f'{c}8', f'=SUM({c}5:{c}7)', 'formula', numfmt=NUMFMT0, bold=True)
    for r, s in [(9, 5), (10, 6), (11, 7)]:
        put(ws, f'{c}{r}', f'={c}{s}/{c}8', 'formula', numfmt=PCTFMT)
for c, vals in [('D', (751, 1277, 386)), ('E', (708, 1695, 493))]:
    for r, v in zip((12, 13, 14), vals): put(ws, f'{c}{r}', v, numfmt=NUMFMT0)
    for r, s, g in [(16, 12, 5), (17, 13, 6), (18, 14, 7)]:
        put(ws, f'{c}{r}', f'={c}{s}/{c}{g}', 'formula', numfmt=PCTFMT)
ns_txt = {'D': '321 / 627 / 115  (Rs Cr)', 'E': '356 / 779 / 153  (Rs Cr)'}
pc_txt = {'D': '57% / 51% / 70%', 'E': '50% / 54% / 69%'}
for c in ('D', 'E'):
    ws[f'{c}15'] = ns_txt[c]; ws[f'{c}15'].font = f_input()
    ws[f'{c}19'] = pc_txt[c]; ws[f'{c}19'].font = f_input()
note(ws, 21, 'HDB reports TWO Ind AS 108 operating segments - Lending and BPO Services (AR2026 segment note) - and discloses the three LENDING '
             'verticals as a book / asset-quality split only (no vertical-level P&L, so the forecast uses one blended yield + cost-of-funds '
             'build below). Vertical history is disclosed for Mar-25 / Mar-26 only in the local PPTs (FY23A/FY24A split n.d.). Mix shift FY26: '
             'Consumer Finance 22.7% -> 24.4% of book (+19% YoY, led by consumer durables, auto and relationship PL), Enterprise 39.3% -> 37.8%, '
             'Asset Finance 38.0% -> 37.7%. Asset Finance carries the highest GNPA (3.8% Mar-26) and the stress that drove credit cost to '
             '2.5%; Consumer GNPA 1.7% but PCR ~70% (unsecured). Secured loans = 74% of book (Mar-26). Gold loans ramped Rs 800 Cr -> '
             '2,007 Cr (1.35% of assets Mar-26; Rs 2,242 Cr disbursed in FY26). Customer franchise 22.9 MM (Mar-26) vs 12.2 MM Mar-23.')

section(ws, 23, '2. Product-wise Gross Loan Book (Rs Cr; Q2FY27 PPT p24) - reference')
for i, h in enumerate(['Sep-25A', 'Jun-26A', 'Sep-26A']):
    col = ['B', 'C', 'D'][i]
    ws[f'{col}23'] = h; ws[f'{col}23'].font = f_yearhdr(); ws[f'{col}23'].fill = fill_hdr; ws[f'{col}23'].alignment = Alignment(horizontal='center')
prod = [
 ('Loan Against Property', (24033, 26422, 27195)), ('Enterprise Business Loan', (2060, 2365, 2525)),
 ('Business Loan (unsecured)', (12181, 11497, 11558)), ('Salaried Personal Loan', (3592, 3584, 3547)),
 ('Gold Loan', (990, 1874, 2007)), ('Commercial Vehicle Loans', (27583, 29503, 29750)),
 ('Construction Equipment Loans', (11672, 12444, 12641)), ('Tractor Loans', (3037, 3062, 3174)),
 ('Consumer Durables Loans', (4610, 6759, 6869)), ('Auto Loans', (9085, 10584, 11070)),
 ('Two-Wheeler Loans', (3412, 3747, 3586)), ('Relationship Personal Loan', (8629, 9448, 9973)),
 ('Micro Lending', (525, 558, 573)),
]
for i, (lab, vals) in enumerate(prod):
    r = 24 + i
    label(ws, r, lab)
    for col, v in zip(['B', 'C', 'D'], vals): put(ws, f'{col}{r}', v, numfmt=NUMFMT0)
label(ws, 37, 'Total Gross Loan Book (Rs Cr)', bold=True)
for col in ['B', 'C', 'D']:
    put(ws, f'{col}37', f'=SUM({col}24:{col}36)', 'formula', numfmt=NUMFMT0, bold=True)
note(ws, 38, 'Totals tie to the deck gross loan book (111,409 / 121,846 / 124,469). Fastest-growing YoY to Sep-26: consumer durables +49%, gold '
             '+103%, auto +22%; unsecured business loans flat (-5%) - management is shrinking the unsecured MSME book.')

section(ws, 40, '3. BPO Services Segment (Rs Cr) [Ind AS 108 segment 2; HDFC Bank outsourced collections / back-office]')
label(ws, 41, 'BPO Revenue (= PL Sale of Services)')
label(ws, 42, 'BPO Costs (= revenue - net income)')
label(ws, 43, 'Net BPO Income (PBT contribution)')
label(ws, 44, 'BPO as % of Total PBT')
for c in ALLC:
    put(ws, f'{c}41', f'=+PL!{c}13', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}42', f'=+PL!{c}85', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}43', f'=+PL!{c}33', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}44', f'=PL!{c}33/PL!{c}42', 'formula', numfmt=PCTFMT)
note(ws, 45, 'BPO revenue fell from Rs 2,634 Cr (FY23A) to Rs 1,217 Cr (FY25A) as HDFC Bank brought work in-house / re-scoped the outsourcing '
             'arrangement (RBI outsourcing scrutiny of the HDFC Bank-HDB arrangement); net contribution Rs 141 -> 158 -> 71 -> 81 Cr, now only '
             '~2.4% of PBT. Employee cost in the P&L includes ~Rs 1,091 Cr of BPO staff (FY26A).')

section(ws, 47, '4. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 48, 'Average Net Advances (Rs Cr)')
label(ws, 49, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 50, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 51, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 52, 'Memo: Model / Audited ratio (%)')
yld_f = [0.1450, 0.1440, 0.1432, 0.1425]
for c, v in zip(HIST, yld_hist): put(ws, f'{c}49', round(v, 5), numfmt=PCTFMT)
for c, v in zip(FCST, yld_f):    put(ws, f'{c}49', v, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    if c == 'B':
        put(ws, f'{c}48', f'=AVERAGE({FY22_LOAN},BS!{c}20)', 'formula')
    else:
        put(ws, f'{c}48', f'=AVERAGE(BS!{p}20,BS!{c}20)', 'formula')
    put(ws, f'{c}50', f'={c}49*{c}48', 'formula', bold=True)
    put(ws, f'{c}51', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}52', f'=IFERROR({c}50/{c}51,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 54, 'HDB reports NIM on average GROSS loans (7.85% / 7.56% / 7.96% FY24-26; 8.35% Q1FY27, 8.23% Q2FY27) but no product-level yield. The '
             'blended yield here is calibrated on AVERAGE NET ADVANCES (BS Loans) so yield x average book reproduces audited Interest Income to '
             '~100% by construction (row 52): implied 14.45% / 14.57% / 14.56% / 14.48% FY23A-26A. Yield HAS NOT fallen with the 2025 repo cuts '
             'because the mix moved toward higher-yield consumer / gold / lower-ticket assets and the unsecured MSME run-down; FY27E-30E '
             'eases 14.50% -> 14.25% (competition, mix toward secured gold / LAP). Model Interest Income (row 50) DRIVES PL!row5 for FY27E-30E.')

section(ws, 56, '5. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 57, 'Debt Securities (NCD + CP) - period-end balance (Rs Cr)')
label(ws, 58, 'Borrowings-other (bank TL/WCDL + ECB + securitisation) - period-end (Rs Cr)')
label(ws, 59, 'Subordinated Liabilities (Tier II + perpetual) - period-end (Rs Cr)')
label(ws, 60, 'Total Borrowings (check, = BS row 15)', bold=True)
label(ws, 62, 'Cost of Funds - Debt Securities (%)')
label(ws, 63, 'Cost of Funds - Subordinated Liabilities (%)')
label(ws, 64, 'Cost of Funds - Borrowings-other (%) - back-solved (hist) / input (fcst)')
label(ws, 65, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 67, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 68, 'Interest Expense - Subordinated (Rs Cr)')
label(ws, 69, 'Interest Expense - Borrowings-other (Rs Cr)')
label(ws, 70, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 71, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 72, 'Memo: Model / Audited ratio (%)')
cof_ds_f  = [0.0735, 0.0725, 0.0720, 0.0720]
cof_sub_f = [0.0820, 0.0810, 0.0800, 0.0800]
cof_bo_f  = [0.0680, 0.0680, 0.0685, 0.0685]
for c, v in zip(ALLC, cof_ds_h + cof_ds_f):   put(ws, f'{c}62', v, numfmt=PCTFMT)
for c, v in zip(ALLC, cof_sub_h + cof_sub_f): put(ws, f'{c}63', v, numfmt=PCTFMT)
for c, v in zip(ALLC, [round(x, 5) for x in cof_bo_h] + cof_bo_f): put(ws, f'{c}64', v, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}57', f'=+BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}58', f'=+BS!{c}12+BS!{c}14', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}59', f'=+BS!{c}13', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}60', f'={c}57+{c}58+{c}59', 'formula', numfmt=NUMFMT0, bold=True)
    ds_p = f'{FY22_DS}' if c == 'B' else f'{p}57'
    bo_p = f'{FY22_BO}' if c == 'B' else f'{p}58'
    sub_p = f'{FY22_SUB}' if c == 'B' else f'{p}59'
    tot_p = f'{FY22_BORTOT}' if c == 'B' else f'{p}60'
    put(ws, f'{c}65', f'=IFERROR({c}70/AVERAGE({tot_p},{c}60),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f'={c}62*AVERAGE({ds_p},{c}57)', 'formula')
    put(ws, f'{c}68', f'={c}63*AVERAGE({sub_p},{c}59)', 'formula')
    put(ws, f'{c}69', f'={c}64*AVERAGE({bo_p},{c}58)', 'formula')
    put(ws, f'{c}70', f'={c}67+{c}68+{c}69', 'formula', bold=True)
    put(ws, f'{c}71', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}72', f'=IFERROR({c}70/{c}71,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 74, 'HDB discloses a blended book cost of borrowings (quarterly annualised 6.93% Mar-26; 7.04% Sep-26) but no audited per-instrument rate. '
             'Debt-securities rate is an input (~7.2-8.0%; NCD coupon / CP yield), subordinated rate input ~8.2-8.4% (Tier II bonds / '
             'perpetual), and the Borrowings-other rate is BACK-SOLVED so rate x average balance reproduces audited Finance Costs to ~100% '
             '(implied ~6.0% / 7.0% / 7.5% / 6.8% FY23A-26A, tracking repo). FY27E-30E: Borrowings-other 6.80-6.85%, NCD 7.35% -> 7.20%. '
             'Total (row 70) DRIVES PL!row7 for FY27E-30E. Finance cost also contains ~Rs 30-40 Cr of lease interest (inside the residual).')

section(ws, 76, '6. Company-Disclosed Operating Parameters (%, deck basis - lending business) [Q4FY26 / Q2FY27 PPT]')
label(ws, 77, 'Net Interest Margin (NII / average gross loans)')
label(ws, 78, 'Lending Cost-to-Income')
label(ws, 79, 'Credit Cost (% of average gross loans)')
label(ws, 80, 'Return on Assets (PAT / average total assets)')
label(ws, 81, 'Return on Equity (PAT / average equity)')
label(ws, 82, 'Gross NPA (Stage 3, % of gross loans)')
label(ws, 83, 'Net NPA (%)')
label(ws, 84, 'Provision Coverage Ratio (Stage 3)')
label(ws, 85, 'CRAR')
label(ws, 86, 'Leverage Ratio (x, total assets / equity)')
co = {
 77: [None, 0.0785, 0.0756, 0.0796], 78: [0.390, 0.427, 0.428, 0.411], 79: [0.020, 0.0133, 0.0214, 0.0250],
 80: [0.030, 0.0303, 0.0216, 0.0219], 81: [0.187, 0.195, 0.147, 0.139], 82: [0.027, 0.019, 0.023, 0.024],
 83: [0.010, 0.006, 0.010, 0.011], 84: [0.651, 0.668, 0.560, 0.555], 85: [0.201, 0.192, 0.192, 0.214],
}
for r, vals in co.items():
    for c, v in zip(HIST, vals):
        if v is not None: put(ws, f'{c}{r}', v, numfmt=PCTFMT)
for c, v in zip(HIST, [5.26, 5.81, 6.00, 5.03]): put(ws, f'{c}86', v, numfmt=XRAT)
note(ws, 88, 'Source: Q4FY26 PPT p33-34 "Key Annual Ratios" / "Performance Through the Years" and Q2FY27 PPT p33 (some FY23 items shown to one decimal '
             'only in the deck). RoE fell 19.5% (FY24A) -> 14.7% -> 13.9% on (a) the FY25-26 credit-cost surge (1.33% -> 2.50%), (b) the equity '
             'swell from the Rs 2,500 Cr primary IPO and (c) a 5.0x leverage vs 5.8-6.0x. Q1/Q2FY27 annualised RoE 14.96% / 14.4% and RoA '
             '2.50% / 2.42% mark the recovery.')

section(ws, 90, '7. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 91, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 92, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 93, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    la = f'{FY22_LOAN}' if c == 'B' else f'BS!{p}20'
    bo = f'{FY22_BORTOT}' if c == 'B' else f'BS!{p}15'
    put(ws, f'{c}91', f'=IFERROR(PL!{c}5/AVERAGE({la},BS!{c}20),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}92', f'=IFERROR(PL!{c}7/AVERAGE({bo},BS!{c}15),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}93', f'={c}91-{c}92', 'formula', numfmt=PCTFMT)

section(ws, 95, '8. Subsidiary Snapshot (memo - none)')
label(ws, 96, 'Consolidation status')
ws['B96'] = ('HDB has NO subsidiary, associate or joint venture (AR2026 Directors\' Report). Standalone == the whole entity; the AR2025 '
             '"consolidated" statements are identical to standalone. HDB is itself a ~74% subsidiary of HDFC Bank.')
ws['B96'].font = f_input()
ws.column_dimensions['B'].width = 52

###############################################################################
# PL forecast formulas
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}50", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}70", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}75)', 'formula')
    put(ws, f'{c}15', f'={p}15*(1+{c}73)', 'formula')
    put(ws, f'{c}17', f'={c}74', 'formula')
    put(ws, f'{c}33', f'={c}76*{c}13', 'formula')
    put(ws, f'{c}26', f'={c}81*BS!{p}22', 'formula')
    put(ws, f'{c}27', f'={c}82*{c}83', 'formula')
    put(ws, f'{c}25', f'={c}28-{c}26-{c}27', 'formula')
    put(ws, f'{c}28', f'={c}84+{c}85', 'formula', bold=True)
    put(ws, f'{c}35', f'={c}34', 'formula')
    put(ws, f'{c}38', f"={c}78*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}44', f'={c}42', 'formula')
    put(ws, f'{c}46', f'={c}79*{c}42', 'formula')
    put(ws, f'{c}47', 0, 'formula')
    put(ws, f'{c}52', f'={c}51', 'formula')
    put(ws, f'{c}56', 0, 'formula')
    put(ws, f'{c}60', f'={c}80', 'formula')
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/{p}15-1,"n/a")', 'formula', numfmt=PCTFMT)

###############################################################################
# BS forecast formulas
###############################################################################
ws = wb['BS']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5', 'formula')
    put(ws, f'{c}6', f'={p}6+PL!{c}51-PL!{c}61', 'formula')
    put(ws, f'{c}20', f'={p}20*(1+{c}51)', 'formula')
    put(ws, f'{c}15', f'={c}53*{c}20', 'formula')
    put(ws, f'{c}11', f'={c}15*($E$11/$E$15)', 'formula')
    put(ws, f'{c}13', f'={c}15*($E$13/$E$15)', 'formula')
    put(ws, f'{c}14', 0, 'formula')
    put(ws, f'{c}12', f'={c}15-{c}11-{c}13-{c}14', 'formula')
    put(ws, f'{c}16', f'={c}54*{c}20', 'formula')
    put(ws, f'{c}21', f'={c}55*{c}15', 'formula')
    put(ws, f'{c}22', f'={p}22*(1+{c}57)', 'formula')
    put(ws, f'{c}23', f'={c}56*{c}20', 'formula')
    put(ws, f'{c}24', f'={c}17-{c}20-{c}21-{c}22-{c}23', 'formula')

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & PROVISIONING - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Gross Advances, GNPA & NNPA (Stage 3 == RBI NPA basis; Ind-AS Note 46 stage tables)')
label(ws, 5, 'Gross Advances (= BS Loans + total ECL allowance; deck "gross loan book")')
label(ws, 6, 'Gross Stage 3 / GNPA (%, of Gross Advances)')
label(ws, 7, 'Net Stage 3 / NNPA (%, deck basis: Net Stage 3 / Gross Advances)')
label(ws, 8, 'Gross Stage 3 / GNPA (Rs Cr) = GNPA% x Gross Advances')
label(ws, 9, 'Provision Coverage Ratio, PCR (%) = Stage-3 ECL / Gross Stage 3')
label(ws, 10, 'Stage-3 ECL Provision (Rs Cr) = PCR x Gross Stage 3')
label(ws, 11, 'Net Stage 3 (Rs Cr) = Gross Stage 3 - Stage-3 ECL Provision')
label(ws, 12, 'Memo: Net Stage 3 / Net Advances (%, BS loans basis)')
label(ws, 13, 'Total ECL / Gross Advances (%)  [hist = computed; fcst = input]')
label(ws, 14, 'Total ECL Allowance (Rs Cr) = row 13 x row 5')
for i, c in enumerate(HIST):
    put(ws, f'{c}5', f'=+BS!{c}20+{c}30', 'formula')
    put(ws, f'{c}6', f'={c}27/{c}29', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}9', f'={c}28/{c}27', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}13', f'={c}30/{c}29', 'formula', numfmt=PCTFMT)
gnpa_f = [0.0240, 0.0225, 0.0215, 0.0205]
pcr_f  = [0.5550, 0.5600, 0.5600, 0.5600]
ecl_f  = [0.0315, 0.0310, 0.0305, 0.0300]
for c, v in zip(FCST, gnpa_f): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(FCST, pcr_f):  put(ws, f'{c}9', v, numfmt=PCTFMT)
for c, v in zip(FCST, ecl_f):  put(ws, f'{c}13', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}5', f'=BS!{c}20/(1-{c}13)', 'formula')
for c in ALLC:
    put(ws, f'{c}8', f'={c}6*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}9*{c}8', 'formula')
    put(ws, f'{c}11', f'={c}8-{c}10', 'formula')
    put(ws, f'{c}7', f'={c}11/{c}5', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}12', f'={c}11/BS!{c}20', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}14', f'={c}13*{c}5', 'formula')
note(ws, 15, 'GNPA (Stage 3) 2.73% / 1.90% / 2.26% / 2.44% FY23A-26A on true gross advances (Rs 70,031 / 90,218 / 106,878 / 118,493 Cr); NNPA 0.99% / '
             '0.62% / 0.99% / 1.09%; PCR 65.1% / 66.8% / 56.0% / 55.5%. Stage 3 == RBI NPA (company-reported); the RBI Annual Financial '
             'Inspection assessed Mar-25 GNPA at Rs 2,547 Cr vs Rs 2,414 Cr reported (divergence Rs 133 Cr; provision shortfall Rs 35 Cr; '
             'notional PAT impact Rs 35 Cr) - incorporated in FY26. PCR fell FY25 (66.8% -> 56.0%) as the Stage-3 pool rose 41% and the mix '
             'moved to secured asset-finance (lower LGD); Q2FY27 55.0%. FY27E-30E: GNPA 2.40% -> 2.05% (Sep-26 2.43%, Jun-26 2.34% - '
             'the peak was 2.81% Sep/Dec-25), PCR 55.5% -> 56%. Total ECL / gross advances 3.15% -> 3.00% (3.21% FY26A, 3.31% FY25A, 3.88% '
             'FY24A) - an input to grossing-up net advances.')

section(ws, 17, '2. Credit Cost (cross-reference to PL)')
label(ws, 18, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
label(ws, 19, 'Credit Cost (bps)')
for c in ALLC:
    put(ws, f'{c}18', f'=+PL!{c}40', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}19', f'={c}18*10000', 'formula', numfmt='#,##0.0')
note(ws, 20, 'Credit cost ran 2.00% / 1.33% / 2.14% / 2.50% FY23A-26A (deck: 2.0 / 1.3 / 2.1 / 2.5%; Rs 1,330 / 1,067 / 2,113 / 2,815 Cr). The FY25-26 '
             'surge reflects stress in the unsecured MSME business-loan, personal-loan and micro books and in used-CV (Stage 3 +41% FY25, +20% '
             'FY26). Quarterly annualised credit cost has now eased: 2.71% (Q2FY26 peak) -> 2.35% -> 2.32% -> 2.37% (Q2FY27). FY27E-30E '
             '2.35% -> 1.85%.')

section(ws, 22, '3. Ind-AS Stage 1/2/3 Detail (Rs Cr; AR2024 p183 / AR2026 p285-286 credit-quality tables) - all four years disclosed')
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
for c, a, b_, d, e, f, g in zip(HIST, s1g, s1p, s2g, s2p, s3g, s3p):
    put(ws, f'{c}23', a, numfmt=NUMFMT); put(ws, f'{c}24', b_)
    put(ws, f'{c}25', d, numfmt=NUMFMT); put(ws, f'{c}26', e)
    put(ws, f'{c}27', f, numfmt=NUMFMT); put(ws, f'{c}28', g)
    put(ws, f'{c}29', f'={c}23+{c}25+{c}27', 'formula')
    put(ws, f'{c}30', f'={c}24+{c}26+{c}28', 'formula')
    put(ws, f'{c}31', f'=IFERROR({c}24/{c}23,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=IFERROR({c}26/{c}25,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'=IFERROR({c}28/{c}27,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'=IFERROR({c}30/{c}29,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 35, 'Stage tables tie to the penny: gross carrying - ECL = BS Loans every year (e.g. FY26A 118,493.35 - 3,803.80 = 114,689.55). Stage 1 ECL '
             'coverage ~1.6-1.7% (FY25A 1.74%, FY26A 1.61%); Stage 2 ~20%; Stage 3 ~55-65%. Reference detail - the forecast is driven off '
             'GNPA% / PCR / total-ECL% rows 6 / 9 / 13, not rolled forward from this table.')

section(ws, 37, '4. Stage-3 Flow & Write-offs (Rs Cr; credit-quality movement tables)')
label(ws, 38, 'Transfers INTO Stage 3 (slippage, gross)')
label(ws, 39, 'Stage-3 matured / repaid (resolutions)')
label(ws, 40, 'Amounts written off (net of recovery)')
label(ws, 41, 'Slippage % = transfers into Stage 3 / opening gross advances')
label(ws, 42, 'Write-offs % = written off / average gross advances')
label(ws, 43, 'New loans originated in year (= disbursements per stage note)')
slip = [3012.98, 2800.69, 4450.35, 5032.88]
mat3 = [2059.75, 1687.72, 1784.39, 1920.30]
wo   = [1841.79, 1217.21, 2075.69, 2531.50]
orig = [44801.76, 60899.25, 66107.50, 68609.17]
for c, a, b_, d, e in zip(HIST, slip, mat3, wo, orig):
    put(ws, f'{c}38', a); put(ws, f'{c}39', b_); put(ws, f'{c}40', d); put(ws, f'{c}43', e)
    p = prev_col(c)
    open_g = f'{FY22_GROSS}' if c == 'B' else f'{p}29'
    put(ws, f'{c}41', f'={c}38/{open_g}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}42', f'={c}40/AVERAGE({open_g},{c}29)', 'formula', numfmt=PCTFMT)
note(ws, 44, 'HDB is an aggressive write-off lender (write-offs 2.4-2.6% of average gross advances in FY25-26 vs ~1.4% FY24). Slippage ratio '
             'jumped to 4.2-4.7% of opening book in FY25-26 (2.9% FY24); gross Stage 3 stays ~2.3% because ~Rs 2.5 Cr of every Rs 5 Cr '
             'slipped is written off in-year. FY22A opening gross Rs 61,326.32 Cr (AR2024 stage note). Written-off pool is still pursued '
             '(recoveries run through the credit-cost line). Modified / restructured book small: gross Rs 337 Cr (0.28%) Mar-26 vs Rs 606 Cr Mar-25.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI, NBFC-UL) - ABSOLUTES DERIVED FROM DISCLOSED %')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base')
label(ws, 5, 'Tier I Capital (Rs Cr) - DERIVED = closing perpetual debt / disclosed "PDI as % of Tier I"')
label(ws, 6, 'Tier II Capital (Rs Cr) - DERIVED = Tier II % x RWA')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
for c, a, b_ in zip(HIST, t1_abs, t2_abs):
    put(ws, f'{c}5', a); put(ws, f'{c}6', b_)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Annual Tier II Increment (Rs Cr) - grows with total borrowings')
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}51-PL!{c}61', 'formula')
    put(ws, f'{c}6', f'={p}6*BS!{c}15/BS!{p}15', 'formula')
    put(ws, f'{c}9', f'={c}6-{p}6', 'formula')
note(ws, 11, 'HDB discloses only CRAR %, Tier I % and Tier II % (AR note 67) plus the closing perpetual-debt balance and "PDI as % of Tier I" - '
             'so absolutes are DERIVED: Tier I = PDI / PDI% (Rs 10,350 / 12,407 / 14,911 / 19,380 Cr FY23A-26A; the FY26 +30% = IPO primary Rs '
             '2,500 Cr + retained profit), RWA = Tier I / Tier I %, Tier II = Tier II% x RWA. Derived within +/-0.1% rounding of the disclosed %s. '
             'PDI = Rs 650 / 1,000 / 1,500 / 1,500 Cr. Tier II instruments: Rs 5,227 Cr privately-placed sub bonds Mar-26 (Rs 4,527 Cr Mar-25). '
             'FY27E-30E: Tier I rolls prior + PAT - dividend (no further equity); Tier II scales with borrowings.')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x) - forecast input')
label(ws, 16, 'Risk Weighted Assets (Rs Cr) - derived (hist.) / driven (fcst)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
for c, v in zip(HIST, rwa_abs): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}25', 'formula')
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
for c, v in zip(FCST, [0.92, 0.92, 0.92, 0.92]): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 19, 'Derived RWA (Rs Cr): FY23A 65,053 / FY24A 87,870 / FY25A 101,640 / FY26A 113,600 = 0.93x / 0.95x / 0.94x / 0.92x of total assets - '
             'high because the book is 100-125% risk-weighted (consumer / unsecured at 125% under the RBI Nov-2023 hike) with little '
             'liquidity. Held 0.92x in FY27E-30E.')

section(ws, 21, '3. Capital Adequacy Ratios')
label(ws, 22, 'Tier I (%)')
label(ws, 23, 'Tier II (%)')
label(ws, 24, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 25, 'RBI Minimum CRAR (%)')
label(ws, 26, 'CRAR - as reported (audited disclosure)')
label(ws, 27, 'Tier I - as reported (audited disclosure)')
for c in ALLC:
    put(ws, f'{c}22', f'={c}5/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'={c}6/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'={c}22+{c}23', 'formula', numfmt=PCTFMT, bold=True)
    put(ws, f'{c}25', 0.15, 'input', numfmt=PCTFMT)
for c, v in zip(HIST, crar_rep): put(ws, f'{c}26', v, numfmt=PCTFMT)
for c, v in zip(HIST, tier1_pct): put(ws, f'{c}27', v, numfmt=PCTFMT)
note(ws, 28, 'Model CRAR reproduces the reported 20.05 / 19.25 / 19.22 / 21.40% FY23A-26A to within 0.01% by construction. CRAR dipped FY24A-25A '
             '(book +29% / +19% on a flat Tier I ratio) and re-based to 21.4% after the Rs 2,500 Cr IPO primary. FY27E-30E: CRAR eases only '
             'modestly toward ~21-22% as retained earnings (~87% of PAT) roughly keep pace with ~12-15% RWA growth - NO equity raise is '
             'required through FY30E; Tier II top-ups (sub bonds) are modelled via the borrowings-linked scaling.')

section(ws, 30, '4. Q2FY27A Reference (30-Sep-2026, standalone) [Q2FY27 PPT]')
label(ws, 31, 'Book Value per Share (Rs)')
label(ws, 32, 'Debt / Equity (x)')
label(ws, 33, 'CRAR (%) / Tier I (%)')
label(ws, 34, 'Liquidity Coverage Ratio (%, quarterly average)')
put(ws, 'B31', 266.7); put(ws, 'B32', 4.9, numfmt=XRAT)
ws['B33'] = '21.37% / 17.36%'; ws['B33'].font = f_input()
put(ws, 'B34', 1.64, numfmt=PCTFMT)
note(ws, 35, 'Reference only. Sep-26: gross borrowings Rs 104,441 Cr; LCR 164% (159% Jun-26; 177% Mar-26); positive cumulative ALM mismatch in every bucket '
             '(1-yr cumulative +Rs 12,318 Cr). Interim dividend Rs 2.00/sh declared 14-Oct-2026 (record date 23-Oct-2026).')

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
label(ws, 6, 'AUM-vs-BS gap (= ECL allowance on loans + minor other) (Rs Cr)')
label(ws, 7, 'Gross AUM / Gross Loan Book (company basis)', bold=True)
label(ws, 8, 'Average Gross AUM (Rs Cr)')
label(ws, 9, 'Gross AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 114689.55)
put(ws, 'B6', 4043.45)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.12, 0.12, 0.13, 0.13]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}20', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'FY26A: On-book net advances Rs 114,689.55 Cr + Rs 4,043.45 Cr gap = Rs 118,733 Cr company AUM (deck 10-yr snapshot). The gap is the Rs '
             '3,803.80 Cr ECL allowance plus ~Rs 240 Cr of other/ off-book (co-lending, minimal DA) - HDB is essentially fully on-book. Gross '
             'carrying value per the stage note is Rs 118,493.35 Cr (deck "gross loan book"). FY27E-30E: on-book from the BS build; the gap grows with ECL.')

section(ws, 13, '2. Franchise & Volume Metrics (standalone, as disclosed)')
label(ws, 14, 'Disbursements (Rs Cr)')
label(ws, 15, 'Disbursements Growth (%, YoY)')
label(ws, 16, 'Branch Network (nos.)')
label(ws, 17, 'Lending Employees (nos.)')
label(ws, 18, 'Customers (MM)')
label(ws, 19, 'Gross AUM / Branch (Rs Cr)')
disb   = [68609.2, 78500, 89500, 102000, 115200]
disb_g = [0.0378, None, None, None, None]
branch = [1730, 1720, 1760, 1800, 1840]
emp    = [62192, 63500, 65500, 67500, 69500]
cust   = [22.9, 25.5, 28.5, 31.5, 34.5]
for c, v in zip(DA_ALL, disb):   put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c in DA_FCST:
    put(ws, f'{c}15', f'={c}14/{da_prev(c)}14-1', 'formula', numfmt=PCTFMT)
put(ws, 'B15', 0.0378, numfmt=PCTFMT)
for c, v in zip(DA_ALL, branch): put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, emp):    put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, cust):   put(ws, f'{c}18', v, numfmt='0.0')
for c in DA_ALL:
    put(ws, f'{c}19', f'={c}7/{c}16', 'formula', numfmt=NUMFMT)
note(ws, 21, 'FY26A: disbursements Rs 68,609 Cr (+3.8% YoY: 15,171 / 15,599 / 17,917 / 19,922 by quarter - H1 cautious on the credit-cost '
             'surge, H2 re-accelerating); 1,730 branches (down from 1,771 Mar-25 and 1,701 Sep-26 - network rationalisation + digital '
             'origination 97%); 62,192 lending employees (88,163 incl. BPO); 22.9 MM customers (+19.7% YoY). H1FY27 disbursements Rs 36,151 '
             'Cr (+17.5% YoY; Q1 17,629 / Q2 18,522). FY27E-30E disbursements +14% / +14% / +13% / +13% after +14% FY27E (H1 run-rate '
             'annualised ~72,300 plus a stronger H2); branches ~+40/yr from Sep-26 base; customers +2.6-3.0 MM/yr.')

section(ws, 23, '3. Memo: Annual History (Rs Cr) [Q4FY26 / Q2FY27 PPT "Performance Through the Years"]')
for col, h in zip(['B', 'C', 'D', 'E', 'F'], ['FY22A', 'FY23A', 'FY24A', 'FY25A', 'FY26A']):
    ws[f'{col}24'] = h; ws[f'{col}24'].font = f_yearhdr(); ws[f'{col}24'].fill = fill_hdr; ws[f'{col}24'].alignment = Alignment(horizontal='center')
label(ws, 25, 'Gross AUM (Rs Cr)')
label(ws, 26, 'Total Income - Lending (Rs Cr)')
label(ws, 27, 'Net Total Income - Lending (Rs Cr)')
label(ws, 28, 'PAT - standalone (Rs Cr)')
label(ws, 29, 'Customers (MM)')
for col, v in zip(['B', 'C', 'D', 'E', 'F'], [61444, 70084, 90235, 107262, 118733]): put(ws, f'{col}25', v, numfmt=NUMFMT0)
for col, v in zip(['B', 'C', 'D', 'E', 'F'], [8943, 9769, 12222, 15084, 17206]): put(ws, f'{col}26', v, numfmt=NUMFMT0)
for col, v in zip(['B', 'C', 'D', 'E', 'F'], [5617, 6257, 7357, 8693, 10386]): put(ws, f'{col}27', v, numfmt=NUMFMT0)
for col, v in zip(['B', 'C', 'D', 'E', 'F'], [1011, 1959, 2461, 2176, 2544]): put(ws, f'{col}28', v, numfmt=NUMFMT0)
for col, v in zip(['C', 'D', 'E', 'F'], [12.2, 15.8, 19.2, 22.9]): put(ws, f'{col}29', v, numfmt='0.0')
note(ws, 31, 'AUM 3-yr CAGR (FY23A-26A) 19.2%, 10-yr 16.4%; PAT 3-yr CAGR 9.1% (FY23A-26A) but +16.9% FY26A. The FY21-22 COVID credit-cost '
             'cycle (credit cost 5.1% FY21, GNPA 4.5%, PAT Rs 391 Cr FY21) is the reference stress case; FY22A PAT Rs 1,011 Cr.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F', 'G']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27', 'Q2FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - HDB FINANCIAL SERVICES (Rs Cr) - company investor-deck presentation basis (LENDING P&L + net BPO)')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q2FY27 investor PPTs "Profit & Loss Statement" pages and stage-wise loan-book pages. The deck P&L is the LENDING business '
            '(interest income + other financial charges folded into non-interest income; BPO shown as one net line) - it will NOT foot to the '
            'statutory PL tab line-for-line, but deck lending PPOP ties to PL row 35 and FY26 quarterly PAT sums to Rs 2,544 Cr. Q3FY26 '
            'employee cost includes Rs 61 Cr (Rs 56 Cr lending) New-Labour-Codes provision (ex-impact: lending PPOP Rs 1,611 Cr, PAT Rs 686 Cr). '
            'Q2FY27 PAT Rs 780 Cr = Rs 781 Cr by arithmetic (rounding).')

def qrow(r, lab, vals, fmt=NUMFMT0):
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is not None: put(ws, f'{c}{r}', v, numfmt=fmt)

qrow(6, 'Gross Loan Book (Rs Cr)', [109342, 111409, 114577, 118493, 121846, 124469])
qrow(7, 'Disbursements (Rs Cr)', [15171, 15599, 17917, 19922, 17629, 18522])
qrow(8, 'Interest Income', [3832, 3887, 3989, 4081, 4262, 4351])
qrow(9, 'Finance Cost', [1740, 1694, 1704, 1682, 1753, 1817])
label(ws, 10, 'Net Interest Income', bold=True)
qrow(11, 'Non-Interest Income (lending: fees, other financial charges, FV)', [330, 339, 378, 371, 363, 357])
label(ws, 12, 'Net Income (lending)', bold=True)
qrow(13, 'Employee Cost (lending)', [685, 679, 750, 709, 759, 747])
qrow(14, 'Other Operating Expenses (lending)', [349, 350, 359, 385, 386, 389])
label(ws, 15, 'Total Operating Expenses (lending)')
label(ws, 16, 'Pre-Provisioning Operating Profit (lending)', bold=True)
qrow(17, 'Credit Cost', [670, 748, 712, 685, 697, 730])
label(ws, 18, 'Profit Before Tax - Lending', bold=True)
qrow(19, 'BPO Income (Net)', [14, 29, 18, 21, 26, 18])
label(ws, 20, 'Profit Before Tax - Total')
qrow(21, 'Tax Expense', [165, 201, 216, 261, 270, 263])
qrow(22, 'Profit After Tax (reported)', [568, 581, 644, 751, 785, 780])
qrow(23, 'EPS - Basic (Rs, non-annualised)', [7.1, 7.0, 7.8, 9.0, 9.5, 9.4], NUMFMT)
qrow(24, 'Book Value per Share (Rs)', [225.4, 233.1, 239.0, 248.9, 256.7, 266.7], NUMFMT)
for c in QCOLS:
    put(ws, f'{c}10', f'={c}8-{c}9', 'formula', numfmt=NUMFMT0, bold=True)
    put(ws, f'{c}12', f'={c}10+{c}11', 'formula', numfmt=NUMFMT0, bold=True)
    put(ws, f'{c}15', f'={c}13+{c}14', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}16', f'={c}12-{c}15', 'formula', numfmt=NUMFMT0, bold=True)
    put(ws, f'{c}18', f'={c}16-{c}17', 'formula', numfmt=NUMFMT0, bold=True)
    put(ws, f'{c}20', f'={c}18+{c}19', 'formula', numfmt=NUMFMT0)

section(ws, 26, 'Stage-wise Loan Book (Rs Cr)')
qrow(27, 'Stage 1 - Gross', [104106, 105794, 109103, 113823, 116704, 118876])
qrow(28, 'Stage 2 - Gross', [2442, 2489, 2260, 1774, 2290, 2571])
qrow(29, 'Stage 3 - Gross', [2794, 3126, 3215, 2896, 2852, 3022])
qrow(30, 'Stage 1 - ECL', [1521, 1441, 1450, 1837, 1872, 1937])
qrow(31, 'Stage 2 - ECL', [497, 498, 448, 359, 454, 490])
qrow(32, 'Stage 3 - ECL', [1584, 1711, 1787, 1608, 1589, 1662])
section(ws, 34, 'Ratios')
label(ws, 35, 'Gross NPA / Stage 3 (%)')
label(ws, 36, 'Net NPA (%, Net Stage 3 / gross loans)')
label(ws, 37, 'PCR - Stage 3 (%)')
for c in QCOLS:
    put(ws, f'{c}35', f'={c}29/({c}27+{c}28+{c}29)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'=({c}29-{c}32)/({c}27+{c}28+{c}29)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}37', f'={c}32/{c}29', 'formula', numfmt=PCTFMT)
qrow(38, 'Credit Cost (%, annualised, % avg loan book, deck)', [0.0248, 0.0271, 0.0250, 0.0235, 0.0232, 0.0237], PCTFMT)
qrow(39, 'NIM (%, annualised, on avg gross loans, deck)', [0.0774, 0.0795, 0.0809, 0.0823, 0.0835, 0.0823], PCTFMT)
qrow(40, 'Cost to Income - lending (%, deck; Q3FY26 reported)', [0.427, 0.407, 0.416, 0.395, 0.399, 0.393], PCTFMT)
qrow(41, 'RoA (%, annualised, deck)', [0.0194, 0.0193, 0.022, 0.0248, 0.0250, 0.0242], PCTFMT)
qrow(42, 'RoE (%, annualised, deck)', [0.1316, 0.1223, 0.132, 0.1483, 0.1496, 0.144], PCTFMT)
qrow(43, 'CRAR (%)', [0.2018, 0.2182, 0.2181, 0.2140, 0.2129, 0.2137], PCTFMT)
qrow(44, 'Tier I (%)', [0.1571, 0.1726, 0.1728, 0.1706, 0.1715, 0.1736], PCTFMT)
qrow(45, 'Cost of Borrowings (%, quarterly annualised)', [0.0757, 0.0727, 0.0728, 0.0693, 0.0697, 0.0704], PCTFMT)
qrow(46, 'Total Borrowings (Rs Cr)', [94077, 92230, 95113, 99230, 102134, 104441])
qrow(47, 'Debt / Equity (x)', [5.3, 5.0, 5.0, 5.0, 5.0, 4.9], XRAT)
qrow(48, 'Customers (MM)', [20.1, 21.0, 22.0, 22.9, 23.9, 24.8], '0.0')
qrow(49, 'Branches (nos.)', [1771, 1749, 1744, 1730, 1710, 1701])
qrow(50, 'Lending Employees (nos.)', [60719, 61332, 61269, 62192, 63546, 61522])
ws.column_dimensions['A'].width = 56
note(ws, 52, 'The quarterly shape: after a Q1-Q2FY26 profit trough (PAT Rs 568 / 581 Cr; credit cost 2.5-2.7%), PAT stepped up to Rs 751 Cr Q4FY26 and '
             'Rs 785 / 780 Cr in Q1 / Q2FY27 (+38% / +34% YoY). NII +15.6% YoY in Q2FY27 vs book +11.7% - NIM widened 7.74% -> 8.23-8.35% '
             'on funding cost 7.57% -> 6.93-7.04% while yields held. Lending cost-to-income fell 42.7% -> 39.3%. Stage 3 peaked Q3FY26 '
             '(Rs 3,215 Cr, 2.81%) and is ~2.3-2.4% now; Q2FY27 stage 2 up Rs 281 Cr QoQ and stage 3 up Rs 170 Cr QoQ -> watch item. CRAR '
             '~21.4% post IPO. H1FY27 PAT Rs 1,565 Cr (+36% YoY) = 62% of FY26A.')

###############################################################################
# Ratios sheet (Rs Mn = Rs Cr x 10)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'HDB FINANCIAL SERVICES - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 740
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is in Rs Crore. '
            'Percentages, x-ratios and per-share (Rs) values are unaffected. CMP (B3) is a manual reference price (default = IPO price '
            'Rs 740) - edit for a live quote; preserved across rebuilds.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Net Total Income', 21), 12: ('Total Operating Expenditure', 28),
         14: ('Impairment (Net)', 38), 15: ('Profit Before Tax', 42),
         16: ('Tax', 48), 17: ('Profit After Tax (PAT)', 51)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}18*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}32*10', 'formula')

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
    put(ws, f'{c}63', f"=+'Asset Quality'!{c}18", 'formula', numfmt=PCTFMT)

section(ws, 65, 'Yields / Costs / Margins')
set_years(ws, 65, ALLC, YALL)
label(ws, 66, 'Yield on Advances (%, = Interest Income / Avg Net Advances)')
label(ws, 67, 'Cost of Funds (%, = Finance Costs / Avg Total Borrowings)')
label(ws, 68, 'Spread (%) = Yield - Cost of Funds')
label(ws, 69, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 70, 'NTI / Average Total Assets (%)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}66', f"=+'Segment Profile'!{c}91", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Segment Profile'!{c}92", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f'={c}66-{c}67', 'formula', numfmt=PCTFMT)
    if c == 'B':
        put(ws, f'{c}69', f'=IFERROR({c}9/(BS!{c}27*10),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f'=IFERROR({c}11/(BS!{c}25*10),"n/a")', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}69', f'=IFERROR({c}9/(AVERAGE(BS!{p}27,BS!{c}27)*10),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f'=IFERROR({c}11/(AVERAGE(BS!{p}25,BS!{c}25)*10),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 72, 'Other Operating Indicators')
set_years(ws, 72, ALLC, YALL)
label(ws, 73, 'Cost to Net Total Income (%, statutory = Total Opex / NTI)')
label(ws, 74, 'Lending Cost-to-Income (%, deck basis)')
label(ws, 75, 'Non-Interest Income / Net Total Income (%)')
label(ws, 76, 'Debt-Equity Ratio (x) = Total Borrowings / Net Worth')
label(ws, 77, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}73', f"=+PL!{c}30", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f"=+PL!{c}77", 'formula', numfmt=PCTFMT)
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
for lab, r in [('Net Profit (Rs Mn)', 85), ('Shares in Issue (Mn, FV Rs 10)', 86), ('EPS (Rs)', 87),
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
note(ws, 99, 'CMP (B3) is a manual reference price (default Rs 740 IPO price). EPS ties as-reported basic (Rs 24.78 / 31.08 / 27.40 / 30.97 FY23A-26A; FV Rs '
             '10, no split). Book Value per share FY26A Rs 248.9 (net worth Rs 20,664 Cr / 83.03 Cr shares). ROAE ties close to the company RoE '
             '(18.7 / 19.5 / 14.7 / 13.9%); FY26A is diluted by the Rs 2,500 Cr IPO primary raised in Jul-2025 (average-equity RoE uses the '
             'pre-IPO opening balance). Dividend yield uses the full-year DPS.')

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
note(ws, 114, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. ROAA ~2.8-3.0% (FY23A-24A) -> ~2.2% (FY25A-26A) as credit cost nearly doubled (1.3% -> '
              '2.5% of loans); leverage (avg assets / avg equity) 6.1x / 6.5x / 6.8x / 6.4x FY23A-26A, falling to ~5.9x as the IPO equity is '
              'absorbed. FORECAST: ROAA recovers to ~2.4% FY27E and ~2.8% by FY30E on credit-cost normalisation and cost-income leverage; with '
              'leverage ~5.9x ROAE rises ~14.5% FY27E -> ~16.5% FY30E (below the 19.5% FY24A peak). FY23A (col B) uses closing balances only '
              '(no FY22A average on this tab), so its ROAE (17.1%) reads below the deck 18.7%.')

section(ws, 116, 'Reference - Management Commentary & Outlook (Q2FY27 results, 14-Oct-2026)')
label(ws, 117, 'Growth')
label(ws, 118, 'Margins / Funding')
label(ws, 119, 'Asset Quality / Credit Cost')
label(ws, 120, 'Operating Leverage')
label(ws, 121, 'Capital / Dividend')
label(ws, 122, 'Guidance status')
ref = {
 117: 'Q2FY27: gross loan book Rs 124,469 Cr (+11.7% YoY, +2.2% QoQ); disbursements Rs 18,522 Cr (+18.7% YoY, +5.1% QoQ); customers 24.8 MM '
      '(+18.4% YoY); secured loans 74% of the book. Enterprise Lending 37.6% / Asset Finance 36.6% / Consumer Finance 25.8%.',
 118: 'NIM 8.23% Q2FY27 (8.35% Q1; 7.95% Q2FY26); NII Rs 2,534 Cr (+15.6% YoY). Cost of borrowings 7.04% (6.93% Mar-26, 7.57% Jun-25). '
      'Borrowing mix: bank TL/WCDL 43%, NCD 28.5%, ECB 12%, securitisation 5.7%, sub debt 5.0%, CP 3.9%, perpetual 1.5%.',
 119: 'GNPA 2.43% Sep-26 (2.81% Sep-25; 2.34% Jun-26); NNPA 1.09%; PCR 55%. Q2FY27 credit cost Rs 730 Cr (2.37% annualised) vs Rs 748 Cr '
      'Q2FY26 (-2.5% YoY). Stage 2 Rs 2,571 Cr (+Rs 281 Cr QoQ) is the watch item.',
 120: 'Lending cost-to-income 39.3% Q2FY27 (40.7% Q2FY26); employee cost Rs 747 Cr; 1,701 branches (down from 1,771 Mar-25) with 97% digital '
      'origination; AI-enabled "Shikhar" productivity programme. Lending employees 61,522.',
 121: 'CRAR 21.37% (Tier I 17.36%); D/E 4.9x; LCR 164%. Interim dividend Rs 2.00/sh declared for FY27 (FY26 total Rs 4.00 = 13.1% payout). '
      'RBI NBFC-UL dividend directions (Nov-2025) frame the pay-out.',
 122: 'The local sources contain NO explicit forward guidance (investor PPTs have no outlook slide; no earnings-call transcript was provided). '
      'FY27E-30E are analyst assumptions calibrated to the H1FY27 run-rate - treat as scenarios, not management targets.',
}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 48
note(ws, 124, 'KEY JUDGEMENTS: (1) Credit-cost normalisation is the earnings lever - 2.50% FY26A -> 2.35% FY27E -> 1.85% FY30E; a 25 bp slower path '
              'costs ~Rs 300 Cr PAT/yr. PL row 78 is the lever. (2) Lending cost-to-income 41.1% -> 37.5%: needs flat headcount against ~14% '
              'book growth. PL row 77. (3) Leverage held ~0.855x borrowings / net advances (BS row 53) so the Rs 2,500 Cr IPO equity does not '
              'dilute RoE further than it already has. (4) NIM ~8.0-8.2% assumes funding cost stays ~7% (no further rate cuts) and unsecured '
              'MSME run-off is offset by gold / LAP growth. (5) BPO line is margin-thin and immaterial to PAT (~2.4% of PBT).')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'HDB FINANCIAL SERVICES LTD - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for HDB Financial Services Ltd (NSE: HDBFS / BSE: 544429; ~74% subsidiary of HDFC Bank), '
            'mirroring the structure and methodology of the companion Northern Arc, Manappuram, Bajaj Finance, Cholamandalam, Tata Capital, '
            'Five-Star and other NBFC models. Built from the FY2023-FY2026 Annual Reports (standalone Ind-AS + RBI disclosure notes), '
            'the Q1FY26-Q2FY27 investor PPTs and the Q1FY26-Q2FY27 result filings - all local source PDFs. See HDB_Financial_Data_Extract.md '
            'for sourcing. HDB reports in Rs Crore; every tab here is Rs Crore (Ratios tab: Rs Million). STANDALONE is the SOLE basis (no '
            'subsidiary / associate / JV). FY27E-30E drivers are calibrated to the H1FY27 run-rate + FY23A-26A ratio history; NO management '
            'guidance exists in the local sources.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR2026 + Q2FY27 PPT)')
ws['B6'] = 'Current Status (FY26A / H1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 48
guid = {
 7:  ('Business', 'Non-deposit-taking, RBI Upper-Layer NBFC; ~74% owned by HDFC Bank. Three lending verticals - Enterprise Lending (LAP, '
      'business loans, salaried PL, gold), Asset Finance (CV, CE, tractor), Consumer Finance (CD, auto, 2W, relationship PL, micro) - plus a '
      'captive BPO arm (collections / back-office for HDFC Bank). 1,701 branches (Sep-26), 24.8 MM customers, 74% secured, ATS ~Rs 1.7 lakh '
      'overall. IPO Jul-2025 (Rs 12,500 Cr: Rs 2,500 Cr fresh + Rs 10,000 Cr OFS at Rs 740).'),
 8:  ('Credit Rating', 'CRISIL AAA/Stable; CARE AAA/Stable (long-term); A1+ short-term.'),
 9:  ('AUM', 'Gross loan book Rs 118,493 Cr Mar-26 (+10.9% YoY; AUM Rs 118,733 Cr per deck); Rs 124,469 Cr Sep-26 (+11.7% YoY). 3-yr AUM CAGR '
      '19.2%, 10-yr 16.4%. FY26 disbursements Rs 68,609 Cr (+3.8%); H1FY27 Rs 36,151 Cr (+17.5%).'),
 10: ('H1FY27 momentum', 'Q2FY27 PAT Rs 780 Cr (+34% YoY); Q1 Rs 785 Cr (+38%). NII +15.6% YoY, NIM 8.23% (8.35% Q1), lending C/I 39.3%, '
      'credit cost 2.37% annualised, RoA 2.42%, RoE 14.4%, GNPA 2.43%, NNPA 1.09%, PCR 55%, CRAR 21.37%. Interim dividend Rs 2/sh.'),
 11: ('Asset Quality', 'GNPA (Stage 3) 2.44% FY26A (2.26% FY25A, 1.90% FY24A, 2.73% FY23A); peaked 2.81% Sep/Dec-25, now ~2.4%. NNPA 1.09%. PCR '
      '55.5% (down from 66.8% FY24A). Write-offs Rs 2,532 Cr FY26 (2.4% of avg book). Credit cost 2.50% FY26A (1.33% FY24A) - unsecured '
      'MSME/PL and used-CV stress. RBI AFI assessed Mar-25 GNPA Rs 133 Cr above reported (notional PAT hit Rs 35 Cr).'),
 12: ('Profitability (FY26A)', 'PAT Rs 2,543.83 Cr (+16.9% YoY; FY25A Rs 2,175.92 Cr, FY24A Rs 2,460.84 Cr). NIM 7.96%; lending C/I 41.1%; '
      'RoA 2.19%; RoE 13.9% (14.7% FY25A; 19.5% FY24A). EPS Rs 30.97. FY26 includes Rs 61 Cr New-Labour-Codes provision (inside employee '
      'cost).'),
 13: ('Capital', 'CRAR 21.40% Mar-26 (Tier I 17.06%, Tier II 4.34%) vs 15% RBI minimum; D/E 5.0x (4.9x Sep-26). Net worth Rs 20,664 Cr after the '
      'Rs 2,500 Cr primary IPO. Perpetual debt Rs 1,500 Cr; Tier II bonds Rs 5,227 Cr. No further equity raise needed in the forecast.'),
 14: ('Dividend', 'DPS Rs 2.00 / 3.00 / 3.00 / 4.00 FY23A-26A (FY26: interim Rs 2 + final Rs 2; payout 13.1%). FY27 interim Rs 2.00 declared '
      '14-Oct-2026. Modelled DPS Rs 5.00 -> 7.25 (payout ~12-13%).'),
 15: ('Group / Promoter', 'HDFC Bank (promoter group 74.1%); institutional investors 16.0%; retail 9.9% (Sep-26). Chairman Arijit Basu (part-time '
      'non-exec, HDFC Bank nominee). MD & CEO G. Ramesh; CFO Jaykumar Shah. NO subsidiary / associate / JV - standalone == whole entity.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Net Total Income (Rs Cr)', 'PL', 21), 20: ('PPOP (Rs Cr)', 'PL', 32),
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
for c, v in zip(['B', 'C', 'D'], [70084, 90235, 107262]):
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
 34: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table (enter CMP), Du Pont, commentary block.'),
 35: ('Segment Profile', 'Lending-vertical book & asset-quality split (FY25A/26A), product-wise book, BPO segment, blended-yield build and three-instrument '
      'cost-of-funds build (the LIVE drivers for PL Interest Income / Finance Costs), company ratio table.'),
 36: ('PL', 'Full standalone Ind-AS P&L FY23A-26A (every line hardcoded) + FY27E-30E; lending vs BPO reconciliation to deck PPOP. NO exceptional items.'),
 37: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year); ties to reported Total Assets.'),
 38: ('Disbursement-AUM', 'Gross AUM build, disbursements / branches / employees / customers, 5-yr annual history.'),
 39: ('Quarterly', 'Q1FY26-Q2FY27 deck-basis lending P&L, stage-wise book, margin / return / capital ratios.'),
 40: ('Asset Quality', 'GNPA / NNPA / PCR on TRUE gross advances; FY23A-26A Ind-AS Stage 1/2/3 table; Stage-3 flow & write-offs.'),
 41: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR - absolutes DERIVED from disclosed %s (PDI-% method); model reproduces reported CRAR.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 44, 'Built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone actuals; every BS column ties to reported Total Assets; BS '
             'CHECK = 0.00 for all forecast years. KEY JUDGEMENT FLAGS: (1) NO management guidance in the local sources - all FY27E-30E drivers '
             'are analyst assumptions anchored to the H1FY27 run-rate; (2) credit-cost normalisation (2.50% -> 1.85%) and lending C/I leverage '
             '(41% -> 37.5%) drive the EPS path - PL rows 77-78 are the levers; (3) Capital adequacy absolutes are DERIVED from disclosed %s '
             '(Tier I = perpetual debt / PDI-%), good to ~0.1%; (4) Asset Quality is on TRUE gross advances (BS loans + ECL), not the net proxy '
             'used in low-ECL models; (5) statutory NTI/opex includes the BPO pass-through (Rs 1,224 Cr) - the deck "Lending" P&L (Quarterly '
             'tab, PL rows 33-35) excludes it; (6) FY25A BS uses AR2026\'s re-presented comparatives; (7) FY23A/FY24A vertical split and FY23A '
             'branches are not disclosed in the local PPTs. Open once in real Excel to confirm a clean recalculation before external use.')

###############################################################################
ORDER = ['Executive Summary', 'Ratios', 'Segment Profile', 'PL', 'BS',
         'Disbursement-AUM', 'Quarterly', 'Asset Quality', 'Capital Adequacy']
wb._sheets = [wb[name] for name in ORDER]
wb.active = 0
wb.save(OUTFILE)
print("saved:", OUTFILE)
print("sheets:", wb.sheetnames)
