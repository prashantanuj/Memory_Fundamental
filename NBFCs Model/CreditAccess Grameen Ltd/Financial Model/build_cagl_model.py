# -*- coding: utf-8 -*-
"""
Builds "CreditAccess Grameen - Financial Model.xlsx"

Mirrors the structure / mechanics of the companion Northern Arc, Manappuram, Sundaram
Finance, Muthoot, Bajaj Finance, Cholamandalam, PNB Housing, L&T Finance, M&M Financial,
IIFL, India Shelter, Aadhar, Aptus, Aavas, Piramal, Bajaj Housing, Five-Star and Tata
Capital models (9 tabs: Executive Summary, Ratios, Segment Profile, PL, BS,
Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy), adapted to CreditAccess
Grameen Ltd's actual STANDALONE disclosure set - the largest NBFC-MFI in India
(non-deposit-taking, systemically important), classical Grameen JLG + SHG model with a
fast-scaling retail-finance (individual / secured) book. Promoter CreditAccess India B.V.
66.24%. FV INR 10. NIL dividend every year (100% retention).

Real data: CAGL_Financial_Data_Extract.md (this folder), from the FY2021-FY2026 Annual
Reports (standalone Ind-AS statements + RBI Master-Direction notes), the Q1FY26-Q1FY27
investor PPTs and the Q1FY27 earnings-call summary (24-Jul-2026) - all local source PDFs.

CAGL reports natively in INR CRORE (no restatement). All tabs are INR Crore EXCEPT
'Ratios' which is INR Million (= Cr x 10). STANDALONE is the SOLE modelling basis - the
only subsidiary is CreditAccess India Foundation (a Section-8 not-for-profit CSR vehicle
with negligible financials); the FY26 Board's-Report "Financial Results" table shows
Consolidated == Standalone to the rupee.

FY23A-FY26A audited standalone actuals (hardcoded) + FY27E-FY30E forecast (driven);
FY22A opening balances also hardcoded for the FY23A averages. The Madura Micro Finance
merger (NCLT 07-Feb-2023, appointed date 01-Apr-2020) was given retrospective effect from
FY22 in AR2023, so the ENTIRE FY22A-FY26A window is one consistent merged entity - NO
basis change inside the model. The script rebuilds the WHOLE workbook on every run; a
live CMP typed into Ratios!B3 is read back and carried forward automatically.

KEY COMPANY-SPECIFIC POINTS (see the data-extract .md for full sourcing):
 * Reports in INR Crore. FV INR 10. NIL dividend EVERY year -> 100% retention funds
   ~20% p.a. book growth with NO equity raise (management explicit: "no additional
   capital required for the INR 50,000 Cr AUM by CY2028 target").
 * NO exceptional items any year. Single Ind AS 108 operating segment (lending to
   members), single geography (domestic). Consol == standalone.
 * THE FY25 MFI-SECTOR CRISIS IS THE WHOLE MODEL: Karnataka Ordinance (Feb-2025) + MFIN
   Guardrails + borrower over-leveraging. GNPA 1.18% -> 4.76%; credit cost 2.1% -> 7.7%
   of AUM; PAT INR 1,446 Cr -> INR 531 Cr (-63%); RoE 24.9% -> 7.7%; Q3FY25 PAT negative.
   FY26 partial recovery (PAT INR 778 Cr, credit cost still 6.7%, RoE 10.7%) with INR
   1,968 Cr of accelerated write-offs. Q1FY27 sharp snap-back: credit cost 0.72%
   (non-annualised), PAT INR 493 Cr in one quarter, RoE 24.4% ann. / 16.0% TTM, NIM 14.4%.
 * PCR (Stage-3 ECL / Stage-3 gross) a healthy ~65-72% - the book is UNSECURED, so ECL
   coverage must be high (contrast the mortgage lenders' structural sub-50% PCR).
 * GNPA policy: Group Lending (JLG/SHG) Stage 3 = 60+ DPD (stricter than RBI 90+);
   Retail-Finance / individual Stage 3 = 90+ DPD. Stage 3 == NPA (no RBI divergence).
 * Capital adequacy: FY25A/FY26A absolutes disclosed (Tier I / Tier II / RWA in AR2026
   Note 49(x)); FY23A/FY24A ARs disclose only %s -> RWA derived at ~0.89x Total Assets,
   Tier I/II back-solved from the disclosed Tier I%/Tier II% (model reproduces the
   reported CRAR to <5 bps). CRAR ~23-25%; forecast drifts toward ~19-20% by FY30E as
   RWA compounds ~20%/yr against retained-earnings-only Tier I - still >15% RBI minimum,
   NO raise modelled.
 * FY27 guidance (Q1FY27 PPT p13): AUM growth 20-25%; NIM 12.8-13.2%; Cost-to-Income
   33-35%; credit cost 3.0-4.0%; RoA 4.0-4.8%; RoE 16-20%. Medium-term INR 50,000 Cr
   AUM by CY2028. Cross-cycle RoA 4.5% / RoE 18-20%.
 * CENTRAL FORECAST CALL: post-crisis normalisation. Credit cost 6.5% (FY26A) -> 3.25%
   FY27E -> 2.25% FY30E (10-yr ex-crisis avg ~2.4%); NIM held ~13% (a gradual yield
   give-back to customers offsets the lower CoF); Cost-to-NTI ~33-34%. RoE rebuilds to
   ~19% (cross-cycle guidance 18-20%). With NIL dividend, ~19% RoE compounds equity fast
   enough to roughly match ~20% RWA growth, so CRAR HOLDS ~24% with NO raise - exactly
   what management says ("no additional capital required for the CY2028 target"). Cash &
   Bank is the BS balancing plug (CHECK = 0).
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "CreditAccess Grameen - Financial Model.xlsx"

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
    ws = wb.create_sheet(name); ws.column_dimensions['A'].width = 64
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

# FY22A opening constants (INR Cr) used for FY23A averages / roll-forwards
FY22_LOAN   = 14765.33                    # Loans, net of ECL
FY22_DS     = 1418.10                     # Debt securities (NCD)
FY22_BO     = 11502.59                    # Borrowings-other + subordinated (11,424.85 + 77.74)
FY22_BORTOT = FY22_DS + FY22_BO           # = 12,920.69
FY22_TA     = 17481.72
FY22_NW     = 4166.91
FY22_GROSS  = 15299.19                    # gross on-book loans (ex-ECL)

###############################################################################
# PL sheet
###############################################################################
ws = new_sheet('PL')
set_title(ws, 'PROFIT & LOSS ACCOUNT - STANDALONE, IND-AS (INR Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, INR Crore (CAGL reports in Crore - no restatement). FY25A/FY26A from AR2026 '
            'p186; FY23A/FY24A from AR2024 p171 (FY23 also in AR2023 p198); FY22A (for averages) from AR2023 p198. Every '
            'revenue / expense LINE ITEM is a hardcoded audited figure; NII, Net Total Income, PPOP, PBT, tax and PAT are '
            'computed and cross-checked against the reported subtotals (memo rows) - the tie is EXACT to the rupee all four '
            'years. NO exceptional items in any year (the FY26 Labour-Codes incremental gratuity/leave of ~INR 18 Cr is only '
            'disclosed per Note 47, not booked; a ~INR 18 Cr one-time labour-code opex hit sits inside Q3FY26). Consolidated '
            '== Standalone to the rupee (only sub is the Section-8 non-profit CAIF). Model Net Total Income (row 24) and '
            'PPOP (row 36) tie EXACTLY to the company deck ("Total Net Income" / PPOP, 10-yr snapshot). FY27E-FY30E computes '
            'every subtotal live.')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income (loans + bank deposits + G-sec, amortised cost)')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fees & Commission Income (mostly insurance distribution income)')
label(ws, 14, 'Fees & Commission Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Net Gain on Fair Value Changes (treasury / mutual-fund MTM)')
label(ws, 16, 'Bad Debts Recovery (post-write-off cash recoveries)')
label(ws, 17, 'Bad Debts Recovery (%, of PRIOR-period Gross Advances) - drives row 16')
label(ws, 18, 'Net Gain on Derecognition (Direct-Assignment upfront gain)')
label(ws, 19, 'Other Income (misc.)')
label(ws, 20, 'Other Income (%, of PRIOR-period Total Assets) - drives row 19')
label(ws, 21, 'Total Non-Interest & Other Income', bold=True)
label(ws, 22, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 24, 'Net Total Income (NTI = NII + Non-Interest & Other Income = Total Income - Finance Costs)', bold=True)
label(ws, 25, 'Net Total Income Growth (%, YoY)')
label(ws, 26, 'Memo: Net Total Income as reported (company deck "Total Net Income")')

section(ws, 27, '3. Operating Expenses')
label(ws, 28, 'Employee Benefits Expense')
label(ws, 29, 'Depreciation & Amortisation')
label(ws, 30, 'Other Expenses')
label(ws, 31, 'Fee & Commission Expense')
label(ws, 32, 'Total Operating Expenditure', bold=True)
label(ws, 33, 'Operating Expenditure Growth (%, YoY)')
label(ws, 34, 'Cost to Net Total Income (%) = Opex / NTI')

label(ws, 36, 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', bold=True)
label(ws, 37, 'Memo: PPOP as presented in company investor deck')
label(ws, 38, 'PPOP Growth (%, YoY)')

label(ws, 40, 'Impairment on Financial Instruments (Net; credit cost incl. write-offs)')
label(ws, 41, 'Impairment Growth (%, YoY)')
label(ws, 42, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 44, 'Profit Before Tax (PBT = PPOP - Impairment)', bold=True)
label(ws, 45, 'PBT Growth (%, YoY)')
label(ws, 46, 'Memo: Profit Before Tax as reported (audited)')

section(ws, 47, 'Tax')
label(ws, 48, 'Current Tax')
label(ws, 49, 'Deferred Tax charge/(credit)')
label(ws, 50, 'Total Tax Expense', bold=True)
label(ws, 51, 'Effective Tax Rate (%) = Tax / PBT')

label(ws, 53, 'Profit After Tax (PAT = PBT - Tax)', bold=True)
label(ws, 54, 'Memo: Profit After Tax as reported (audited)')
label(ws, 55, 'PAT Growth (%, YoY)')

section(ws, 57, 'Memo: Other Comprehensive Income')
label(ws, 58, 'Other Comprehensive Income / (Loss) (net of tax)')
label(ws, 59, 'Total Comprehensive Income', bold=True)

section(ws, 61, 'Dividend')
label(ws, 62, 'Dividend Per Share (INR, FV INR 10)')
label(ws, 63, 'Equity Dividend for the Year (INR Cr, = DPS x period-end shares)')
label(ws, 64, 'Payout Ratio (%, of PAT)')

section(ws, 66, 'Per-Share Data (linked from BS)')
label(ws, 67, 'Period-end Shares Outstanding (Cr, FV INR 10)')
label(ws, 68, 'EPS (INR) - reported basic (FY23A-26A) / PAT / period-end shares (FY27E+)', bold=True)
label(ws, 69, 'EPS as reported - basic (INR)')
label(ws, 70, 'Memo: EPS = PAT / period-end shares (all years)')

hist_ii    = [3327.13, 4900.11, 5546.76, 5762.64]
hist_fc    = [1212.88, 1732.44, 1947.56, 1899.08]
hist_fee   = [19.51, 92.42, 101.63, 135.88]
hist_fv    = [18.14, 34.51, 51.43, 37.56]
hist_bdr   = [58.09, 47.69, 29.02, 48.89]
hist_da    = [122.25, 91.94, 23.49, 73.95]
hist_oi    = [5.64, 5.98, 3.81, 3.62]
hist_emp   = [515.24, 669.43, 730.36, 879.09]
hist_dep   = [49.84, 51.15, 62.22, 63.08]
hist_oe    = [264.59, 324.78, 376.52, 409.49]
hist_fce   = [1.80, 3.90, 1.10, 3.20]
hist_ntidk = [2337.88, 3440.21, 3808.58, 4163.46]
hist_ppdk  = [1506.41, 2390.95, 2638.38, 2808.60]
hist_imp   = [401.02, 451.77, 1929.51, 1775.40]
hist_ct    = [238.23, 544.57, 388.25, 244.89]
hist_dt    = [41.13, -51.32, -210.78, 10.67]
hist_pbtr  = [1105.39, 1939.18, 708.87, 1033.20]
hist_patr  = [826.03, 1445.93, 531.40, 777.64]
hist_oci   = [8.41, -14.69, -27.19, 51.13]
hist_dps   = [0.0, 0.0, 0.0, 0.0]
hist_epsr  = [52.04, 90.88, 33.32, 48.63]
for c, v in zip(HIST, hist_ii):    put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):    put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):   put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fv):    put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_bdr):   put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_da):    put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_oi):    put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_emp):   put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_dep):   put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_oe):    put(ws, f'{c}30', v)
for c, v in zip(HIST, hist_fce):   put(ws, f'{c}31', v)
for c, v in zip(HIST, hist_ntidk): put(ws, f'{c}26', v, 'formula')
for c, v in zip(HIST, hist_ppdk):  put(ws, f'{c}37', v, 'formula')
for c, v in zip(HIST, hist_imp):   put(ws, f'{c}40', v)
for c, v in zip(HIST, hist_ct):    put(ws, f'{c}48', v)
for c, v in zip(HIST, hist_dt):    put(ws, f'{c}49', v)
for c, v in zip(HIST, hist_pbtr):  put(ws, f'{c}46', v, 'formula')
for c, v in zip(HIST, hist_patr):  put(ws, f'{c}54', v, 'formula')
for c, v in zip(HIST, hist_oci):   put(ws, f'{c}58', v)
for c, v in zip(HIST, hist_dps):   put(ws, f'{c}62', v)
for c, v in zip(HIST, hist_epsr):  put(ws, f'{c}69', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}21', f'={c}13+{c}15+{c}16+{c}18+{c}19', 'formula', bold=True)
    put(ws, f'{c}24', f'={c}9+{c}21', 'formula', bold=True)
    put(ws, f'{c}32', f'={c}28+{c}29+{c}30+{c}31', 'formula', bold=True)
    put(ws, f'{c}34', f'=IFERROR({c}32/{c}24,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'={c}24-{c}32', 'formula', bold=True)
    put(ws, f'{c}42', f"=IFERROR({c}40/AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5),\"n/m\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}44', f'={c}36-{c}40', 'formula', bold=True)
    put(ws, f'{c}50', f'={c}48+{c}49', 'formula', bold=True)
    put(ws, f'{c}51', f'=IFERROR({c}50/{c}44,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}53', f'={c}44-{c}50', 'formula', bold=True)
    put(ws, f'{c}59', f'={c}53+{c}58', 'formula', bold=True)
    put(ws, f'{c}63', f'={c}62*BS!{c}10', 'formula')
    put(ws, f'{c}64', f'=IFERROR({c}63/{c}53,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f'=+BS!{c}10', 'formula')
    put(ws, f'{c}70', f'={c}53/{c}67', 'formula')
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'=IFERROR({c}21/{p}21-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}25', f'=IFERROR({c}24/{p}24-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'=IFERROR({c}32/{p}32-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}38', f'=IFERROR({c}36/{p}36-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}41', f'=IFERROR({c}40/{p}40-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}45', f'=IFERROR({c}44/{p}44-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'=IFERROR({c}53/{p}53-1,"n/m")', 'formula', numfmt=PCTFMT)

for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}17', f"=IFERROR({c}16/'Asset Quality'!{p}5,\"n/a\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}20', f'=IFERROR({c}19/BS!{p}25,"n/a")', 'formula', numfmt=PCTFMT)

for c in HIST:
    put(ws, f'{c}68', f'=+{c}69', 'formula', bold=True)
for c in FCST:
    put(ws, f'{c}68', f'={c}53/{c}67', 'formula', bold=True)

note(ws, 72, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven by '
             'the Segment Profile tab blended-yield build and two-bucket cost-of-funds build (Sections 2 & 3 there), '
             'calibrated so model = audited to ~100% for FY23A-FY26A. Fees & commission +14-16%/yr (insurance-distribution '
             'income scaling with borrowers). FV gain held ~flat (small treasury line). Bad-debt recovery ~0.15-0.20% of '
             'prior gross advances (elevated post-crisis as the ~INR 19 lakh written-off pool is worked). Direct-assignment '
             'upfront gain a modest absolute input (INR 40-70 Cr; volatile - INR 0-122 Cr historically). Opex driven off a '
             'target Cost-to-NTI ratio (guidance 33-35% FY27). Credit cost (row 40) driven off Asset Quality at the '
             'normalising rate (3.25% FY27E of avg gross advances -> 2.25% FY30E; guidance 3.0-4.0% FY27; 10-yr ex-crisis '
             'avg ~2.4%). Effective tax ~25.2%. Deferred tax nil in forecast. DPS held at NIL (company has never paid a '
             'dividend - 100% retention funds the growth with no equity raise).')

section(ws, 74, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 75, 'Fees & Commission Income Growth (%, YoY)')
label(ws, 76, 'Net Gain on Fair Value Changes (INR Cr, absolute)')
label(ws, 77, 'Bad Debts Recovery (%, of PRIOR-period Gross Advances)')
label(ws, 78, 'Net Gain on Derecognition / Direct Assignment (INR Cr, absolute)')
label(ws, 79, 'Other Income (%, of PRIOR-period Total Assets)')
label(ws, 80, 'Target Cost to Net Total Income (%) - drives Total Operating Expenditure')
label(ws, 81, 'Credit Cost (%, of Average Gross Advances)')
label(ws, 82, 'Effective Tax Rate (%, of PBT)')
label(ws, 83, 'Dividend Per Share (INR)')
fee_g    = [0.16, 0.15, 0.15, 0.14]
fv_abs   = [40.00, 40.00, 42.00, 42.00]
bdr_r    = [0.0020, 0.0018, 0.0016, 0.0015]
da_abs   = [45.00, 50.00, 60.00, 70.00]
oi_r     = [0.00012, 0.00012, 0.00012, 0.00012]
cti_tgt  = [0.3400, 0.3350, 0.3300, 0.3300]
cc_rate  = [0.0325, 0.0275, 0.0250, 0.0225]
tax_rate = [0.2520, 0.2520, 0.2520, 0.2520]
dps_fcst = [0.00, 0.00, 0.00, 0.00]
for c, v in zip(FCST, fee_g):    put(ws, f'{c}75', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_abs):   put(ws, f'{c}76', v, numfmt=NUMFMT)
for c, v in zip(FCST, bdr_r):    put(ws, f'{c}77', v, numfmt=PCTFMT)
for c, v in zip(FCST, da_abs):   put(ws, f'{c}78', v, numfmt=NUMFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, cti_tgt):  put(ws, f'{c}80', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}81', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}82', v, numfmt=PCTFMT)
for c, v in zip(FCST, dps_fcst): put(ws, f'{c}83', v, numfmt=NUMFMT)
note(ws, 85, 'FY27E-30E drivers calibrated to CAGL FY23A-26A ratio history + the Q1FY27 guidance (PPT p13 / call '
             '24-Jul-2026): AUM growth 20-25% (model net advances +23% FY27E easing to +18% FY30E); NIM 12.8-13.2% (model '
             'blended yield on avg net advances eases 22.5% -> 21.0% as a guided ~50 bps H2FY27 lending-rate cut and further '
             'gradual cuts are passed to customers, roughly matched by a lower CoF); Cost-to-Income 33-35% (model 34.0% -> '
             '33.0%); credit cost 3.0-4.0% FY27 -> model 3.25% FY27E normalising to 2.25% FY30E. Tax 25.2%. DPS NIL.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (INR Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, INR Crore. FY25A/FY26A from AR2026 p186; FY23A/FY24A from AR2024 p170 (FY23 also '
            'AR2023 p196); FY22A opening (for FY23A averages) from AR2023 p196. Every historical column ties EXACTLY to '
            'reported Total Assets (INR 21,858.06 / 28,846.01 / 27,802.23 / 31,929.84 Cr FY23A-26A; FY24A on the AR2024 '
            'original basis - AR2025/26 re-present FY24 at 28,870.68 by grossing derivative asset + liability +24.67, no '
            'equity effect). "Other Liabilities & Provisions" (row 16) is the residual = Total Assets - Total Borrowings - '
            'Net Worth. FY27E-FY30E: Cash & Cash Equivalents (row 24) is the deliberate balancing item - CHECK (row 30) = '
            'exactly 0.00 every forecast year. CAGL is NON-deposit-taking; funding is Debt Securities (secured NCD) + '
            'Borrowings-other (bank term loans + ECB + securitisation + working-capital loans); Subordinated liabilities '
            'were redeemed to nil by FY26A. Goodwill INR 375.68 Cr (MMFL merger) is inside Fixed Assets (row 22).')

section(ws, 4, 'Liabilities & Equity')
label(ws, 5, 'Equity Share Capital (FV INR 10)')
label(ws, 6, 'Other Equity (Reserves & Surplus incl. securities premium, statutory reserve, retained earnings)')
label(ws, 7, 'Net Worth (accounting)', bold=True)
label(ws, 9, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV) - drives BVPS/EPS')
label(ws, 10, 'Period-end Shares Outstanding (Cr) [alias for PL link]')
label(ws, 11, 'Debt Securities (secured Non-Convertible Debentures)')
label(ws, 12, 'Borrowings Other than Debt Securities (bank TL + ECB + securitisation + WCL)')
label(ws, 13, 'Subordinated Liabilities (redeemed to nil by FY26A)')
label(ws, 14, 'Lease Liabilities (shown inside Other Liabilities row 16; kept 0 here)')
label(ws, 15, 'Total Borrowings', bold=True)
label(ws, 16, 'Other Liabilities & Provisions (deriv. liab + payables + other fin. liab. incl. leases + provisions + tax + non-fin.)')
label(ws, 17, 'Total Liabilities & Equity', bold=True)
hist_esc = [158.91, 159.38, 159.72, 160.20]
hist_oe_ = [4948.03, 6410.57, 6796.22, 7682.02]
hist_ds  = [1672.35, 2042.12, 1541.75, 912.25]
hist_bo  = [14562.00, 19773.65, 18878.73, 22728.88]
hist_sub = [77.91, 25.24, 25.29, 0.00]
hist_lease = [0.00, 0.00, 0.00, 0.00]
hist_olp = [438.86, 435.05, 400.52, 446.49]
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
label(ws, 21, 'Investments (mutual funds + GoI securities + equity)')
label(ws, 22, 'Fixed Assets (PP&E + ROU + Goodwill + Other Intangibles + Intangibles-under-dev)')
label(ws, 23, 'Other Assets (bank bal. other + derivatives + other fin. + current-tax + DTA + non-fin.)')
label(ws, 24, 'Cash & Cash Equivalents (balancing item)')
label(ws, 25, 'Total Assets', bold=True)
hist_loan = [19043.34, 25104.99, 24274.45, 27922.73]
hist_inv  = [454.53, 1438.91, 893.01, 1075.35]
hist_fa   = [602.95, 613.60, 607.08, 587.63]
hist_oa   = [415.84, 581.34, 756.41, 1192.85]
hist_cash = [1341.40, 1107.17, 1271.28, 1151.28]
for c, v in zip(HIST, hist_loan): put(ws, f'{c}20', v)
for c, v in zip(HIST, hist_inv):  put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_fa):   put(ws, f'{c}22', v)
for c, v in zip(HIST, hist_oa):   put(ws, f'{c}23', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}24', v)
for c in ALLC:
    put(ws, f'{c}25', f'=SUM({c}20:{c}24)', 'formula', bold=True)

label(ws, 27, 'Interest Earning Assets (INR Cr) = Loans + Investments')
label(ws, 28, 'Memo: reported Total Assets (audited) - historical tie')
label(ws, 30, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
rep_ta = [21858.06, 28846.01, 27802.23, 31929.84]
for c, v in zip(HIST, rep_ta): put(ws, f'{c}28', v, 'formula')
for c in ALLC:
    put(ws, f'{c}27', f'={c}20+{c}21', 'formula')
    put(ws, f'{c}30', f'={c}25-{c}17', 'check', numfmt=NUMFMT0)
note(ws, 31, 'Each FY23A-26A column ties to reported Total Assets to the rupee (Data Extract Section 1). "Fixed Assets" '
             '(row 22) = PP&E + right-of-use asset + Goodwill (INR 375.68 Cr, the MMFL merger, unchanged FY22A-26A) + other '
             'intangibles (core-banking + LOS/LMS software) + intangible assets under development. "Other Assets" (row 23) '
             'is dominated by the deferred-tax asset (INR 327.86 Cr FY26A, swollen by the FY25 crisis-year DTA build) and '
             'the cross-currency-swap derivative MTM on the ECB hedge (INR 569.40 Cr FY26A - up sharply on FX moves; '
             'volatile), plus bank balances held as borrowing security, current-tax assets and other financial assets. '
             '"Other Liabilities & Provisions" (row 16) = derivative liability + trade/other payables + other financial '
             'liabilities (incl. lease liabilities) + provisions + current-tax liab + other non-financial liab. FY27E-30E: '
             'Cash & Cash Equivalents is the balancing plug; CHECK = 0.00 every year.')

section(ws, 33, 'Memo: Borrowing Mix (%, of total liabilities incl. off-BS) [Q1FY27 PPT p43]')
label(ws, 34, 'Banks - Term Loans + Cash Credit %')
label(ws, 35, 'Foreign - ECB + Foreign NCD %')
label(ws, 36, 'Direct Assignment & Securitisation %')
label(ws, 37, 'Financial Institutions + NBFCs + Domestic NCD (Public + Private) %')
put(ws, 'E34', 0.608, numfmt=PCTFMT); put(ws, 'E35', 0.239, numfmt=PCTFMT)
put(ws, 'E36', 0.061, numfmt=PCTFMT); put(ws, 'E37', 0.092, numfmt=PCTFMT)
put(ws, 'B34', 0.66, numfmt=PCTFMT); put(ws, 'B35', 0.09, numfmt=PCTFMT)
put(ws, 'B36', 0.11, numfmt=PCTFMT); put(ws, 'B37', 0.14, numfmt=PCTFMT)
note(ws, 38, 'Liability mix Q1FY27 (PPT p43): Banks TL+CC 60.8% : Foreign ECB 21.7% + Foreign NCD 2.2% : DA & '
             'Securitisation 6.1% : FIs 3.9% + NBFCs 2.2% + Private NCD 1.7% + Public NCD 1.4%. Foreign borrowings 23.9% of '
             'liabilities (vs ~9% five years ago) - a deliberate diversification; USD 300 mn+ raised via ECB in FY26, min '
             'tenure 3 years, back-ended repayment (ALM-positive). 73% long-term (>= 2 yr). 76 lenders (44 commercial banks, '
             '24 foreign, 3 FIs, 5 NBFCs). On-BS the two-bucket split for the cost-of-funds build (Segment Profile Section 3) '
             'is Debt Securities (row 11, ~4% of borrowings) vs Borrowings-other + Subordinated (row 12+13).')

section(ws, 40, 'Memo: Market Reference')
label(ws, 41, 'BSE / NSE Scrip Code')
label(ws, 42, 'FV per share (INR)')
label(ws, 43, 'Promoter / Shareholding (Jun-2026)')
label(ws, 44, 'Regulator')
label(ws, 45, 'Credit Rating')
ws['E41'] = 'BSE 541770 / NSE CREDITACC'; ws['E41'].font = f_input()
ws['E42'] = 'INR 10'; ws['E42'].font = f_input()
ws['E43'] = 'CreditAccess India B.V. (Netherlands) 66.24%; FPI/foreign ~19%, MFs ~8%, retail/other ~7%'; ws['E43'].font = f_input()
ws['E44'] = 'Reserve Bank of India - NBFC-MFI, Systemically Important Non-Deposit-taking. Largest NBFC-MFI in India (16.8% of NBFC-MFI GLP, Mar-2026).'; ws['E44'].font = f_input()
ws['E45'] = 'CRISIL AA- (Stable) / ICRA AA- (Stable) / India Ratings AA- (Stable) long-term; CareEdge Global BB- (Stable) on foreign NCD; M-CRIL M1C1 (highest MFI grade)'; ws['E45'].font = f_input()
note(ws, 46, 'The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); '
             'enter a live quote for P/E, P/BV, P/ABV and dividend yield. FV INR 10 throughout - NO split, NO bonus; equity '
             'share capital creeps 158.91 -> 160.20 Cr only on ESOP exercise. NO equity raise since the Aug-2021 QIP '
             '(INR 800 Cr). NIL dividend every year (100% retention).')

section(ws, 48, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 49, 'Net Advances (Loans) Growth Rate (%, YoY)')
label(ws, 50, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 51, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 52, 'Face Value (INR)')
label(ws, 53, 'Investments (% of Total Borrowings)')
label(ws, 54, 'Other Assets (% of Net Advances)')
label(ws, 55, 'Fixed Assets Growth Rate (% p.a.)')
put(ws, 'B52', 10)
loan_g   = [0.23, 0.22, 0.20, 0.18]
bor_mult = [0.86, 0.86, 0.87, 0.87]
olp_pct  = [0.016, 0.016, 0.016, 0.016]
inv_pct  = [0.045, 0.043, 0.041, 0.040]
oa_pct   = [0.038, 0.036, 0.035, 0.034]
fa_g     = [0.06, 0.06, 0.05, 0.05]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}50', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}55', v, numfmt=PCTFMT)
note(ws, 57, 'Net Advances growth 23% FY27E -> 18% FY30E (FY26A on-book +15.0%; company FY27 guidance AUM 20-25%; '
             'medium-term INR 50,000 Cr AUM by CY2028 - the model reaches ~INR 50,000 Cr gross AUM around FY29E). '
             'Borrowings / Net Advances multiple 0.85x (FY26A) -> 0.87x FY30E, Gross D/E ~3.0x -> ~3.1x: because with NIL '
             'dividend a ~19% RoE compounds equity almost as fast as the ~20% book growth, the balance sheet does NOT need '
             'to re-lever and CRAR holds ~24% (Capital Adequacy tab) - management is explicit that NO equity raise is '
             'needed for the CY2028 target. Other Liabilities ~1.6% of Net Advances. Investments 4.0-4.5% of borrowings '
             '(G-sec + MF liquidity buffer). Other Assets ~3.4-3.8% of Net Advances (FY26A 4.27% - normalises as the '
             'crisis-year DTA and the FX-swap MTM unwind). Fixed Assets +5-6%/yr (branch network 2,236 -> ~2,670 by FY30E). '
             'Equity share capital held flat (no raise; ESOP creep not modelled). Cash & Bank is the balancing plug - it '
             'runs elevated at ~7-9% of assets through the forecast, in line with the fat post-crisis liquidity buffer CAGL '
             'now carries (Q1FY27 C&CE alone was 10.4% of total assets).')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'YIELD & FUNDING PROFILE (CAGL reports ONE Ind AS 108 segment - lending to members, within India)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Product & Borrower Mix (%, MD&A / investor-deck disclosure, non-GAAP MIS)')
label(ws, 5, 'Income-Generation (JLG + SHG group) Loans - % of Gross AUM')
label(ws, 6, 'Retail Finance (individual, incl. secured / mortgage) - % of Gross AUM')
label(ws, 7, 'Home-Improvement + Family-Welfare + Emergency Loans - % of Gross AUM')
label(ws, 8, 'Rural borrowers - % of borrower base')
label(ws, 9, 'Karnataka + Maharashtra + Tamil Nadu - % of Gross AUM (top-3 states)')
label(ws, 10, 'Districts / States of operation')
igl_pct = [0.955, 0.926, 0.896, 0.762]
rf_pct  = [0.008, 0.027, 0.059, 0.181]
oth_pct = [0.037, 0.047, 0.045, 0.057]
rural   = [0.85, 0.86, 0.86, 0.87]
top3    = [0.743, 0.725, 0.716, 0.690]
dists   = [352, 383, 423, 451]
for c, v in zip(HIST, igl_pct): put(ws, f'{c}5', v, numfmt=PCTFMT)
for c, v in zip(HIST, rf_pct):  put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(HIST, oth_pct): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c, v in zip(HIST, rural):   put(ws, f'{c}8', v, numfmt=PCTFMT)
for c, v in zip(HIST, top3):    put(ws, f'{c}9', v, numfmt=PCTFMT)
for c, v in zip(HIST, dists):   put(ws, f'{c}10', v, numfmt=NUMFMT0)
note(ws, 12, 'CAGL discloses NO Ind AS 108 segment P&L - it "operates in a single business segment i.e. lending to members, '
             'having similar risks and returns" and a single geography (domestic) (AR2026 Note 44). ~76% of AUM is '
             'Income-Generation JLG + SHG group loans (weekly / bi-weekly Kendra collections); the fast-scaling Retail '
             'Finance book (individual, incl. secured / mortgage; INR 1,543 Cr FY25A -> INR 5,362 Cr FY26A, 18.1% of AUM -> '
             '20.6% Q1FY27) graduates high-vintage customers to higher-ticket products. Rural 87% of borrowers; 16 states + '
             '1 UT, 451 districts. State concentration is the key risk - Karnataka 29.4% of AUM, MH 22.0%, TN 17.6% (top-3 '
             '69%); the Feb-2025 Karnataka Micro Loan Ordinance was a central trigger of the FY25 stress. Because there is '
             'no segment P&L, the forecast (below) uses a single blended-yield + two-bucket cost-of-funds build - the same '
             'method the PNB Housing / India Shelter / Aadhar / Aavas / Five-Star models use for a single-segment lender.')

section(ws, 14, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 15, 'Average Net Advances (INR Cr)')
label(ws, 16, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 17, 'Model Interest Income (INR Cr)', bold=True)
label(ws, 18, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 19, 'Memo: Model / Audited ratio (%)')
yld = [19.680, 22.196, 22.474, 22.080, 22.50, 22.00, 21.50, 21.00]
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
note(ws, 21, 'CAGL discloses a company-wide "portfolio yield" (on avg on-book loans: 20.6% FY25A / 20.6% FY26A / 21.8% '
             'Q1FY27) but no product-level yield. The blended yield here is calibrated on AVERAGE NET ADVANCES (BS Loans) so '
             'that yield x average book reproduces the audited Interest Income line (row 18) to ~100% for FY23A-FY26A (row '
             '19) - implied yields 19.68% / 22.20% / 22.47% / 22.08%. This runs ~1.5-2 pts above the deck "portfolio yield" '
             'because the deck denominator includes the sold/securitised pool and statutory Interest Income also carries '
             '~INR 60-110 Cr/yr of bank-deposit + G-sec interest. FY27E-30E held 22.50% -> 21.00%: Q1FY27 portfolio yield '
             'jumped +60 bps QoQ purely on LOWER interest reversals (Stage-3 interest de-recognised INR 48.3 Cr vs INR 88.2 '
             'Cr YoY), not repricing; management then plans a ~50 bps lending-rate cut in H2FY27 and further gradual cuts, '
             'passed to customers (offset by a lower CoF, keeping NIM in the guided 12.8-13.2% band). Row 17 DRIVES PL!row5 '
             'for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 23, '3. Borrowings by Bucket & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 24, 'Debt Securities (secured NCD) - period-end balance (INR Cr)')
label(ws, 25, 'Borrowings-other + Subordinated (bank TL + ECB + securitisation + WCL) - period-end (INR Cr)')
label(ws, 26, 'Total Borrowings (check, = BS row 15)', bold=True)
label(ws, 28, 'Cost of Funds - Debt Securities / NCD (%)')
label(ws, 29, 'Cost of Funds - Borrowings-other + sub (%, blended; back-solved on history)')
label(ws, 30, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 32, 'Interest Expense - Debt Securities (INR Cr)')
label(ws, 33, 'Interest Expense - Borrowings-other + sub (INR Cr)')
label(ws, 34, 'Total Interest Expense by Bucket (INR Cr)', bold=True)
label(ws, 35, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 36, 'Memo: Model / Audited ratio (%)')
for c in ALLC:
    put(ws, f'{c}24', f'=+BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}25', f'=BS!{c}12+BS!{c}13+BS!{c}14', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}26', f'={c}24+{c}25', 'formula', numfmt=NUMFMT0, bold=True)
cof_ds = [9.30, 9.30, 9.30, 9.30, 9.30, 9.20, 9.10, 9.00]
cof_bo = [8.180, 9.060, 9.200, 8.570, 9.05, 8.90, 8.80, 8.70]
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
note(ws, 38, 'CAGL discloses a blended Weighted-Avg Cost of Borrowing (9.8% FY24A/FY25A, 9.5% FY26A, 9.2% Q1FY27; marginal '
             '~8.8%) but no audited per-instrument rate. Debt Securities are only ~4% of borrowings; the NCD rate is set at '
             '~9.3% (public / private NCD coupons ~9.1-10.5%) and the Borrowings-other + sub rate (row 29) is BACK-SOLVED so '
             'rate x AVERAGE(prior,current) balance reproduces the audited Finance Costs line (row 35) to ~100% for '
             'FY23A-FY26A (row 36) - implied blended CoF ~8.3% / 9.1% / 9.2% / 8.6% FY23A-26A. FY23A/FY26A sit a touch below '
             'the deck Wgtd-avg COB because a two-point balance average understates a year of rapid year-end borrowing '
             'draw-down. FY27E-30E: rates ease ~10-15 bps/yr as the repo-easing cycle and the growing lower-cost foreign '
             '(ECB) share transmit; blended CoF eases ~9.05% -> ~8.70% (management: broadly stable, +10-15 bps possible from '
             'longer-tenure ECB). Row 34 DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 40, '4. Company-Disclosed Operating Parameters (%, reference only) [Q1FY27 PPT p17 "10-Year Snapshot"]')
label(ws, 41, 'Portfolio Yield (company basis, on avg on-book loans)')
label(ws, 42, 'Cost of Borrowings (company basis, Wgtd avg)')
label(ws, 43, 'Interest Spread (company basis)')
label(ws, 44, 'Net Interest Margin (NIM, company basis)')
label(ws, 45, 'Cost to Income (company deck basis)')
label(ws, 46, 'Credit Cost (%, of average AUM, company basis)')
label(ws, 47, 'Return on Average Assets (company basis)')
label(ws, 48, 'Return on Average Equity (company basis)')
co_yld = [0.189, 0.209, 0.206, 0.206]
co_cob = [0.094, 0.098, 0.098, 0.095]
co_spr = [0.095, 0.111, 0.108, 0.111]
co_nim = [0.116, 0.130, 0.129, 0.134]
co_cti = [0.364, 0.305, 0.307, 0.325]
co_ccb = [0.024, 0.021, 0.077, 0.067]
co_roa = [0.042, 0.056, 0.019, 0.027]
co_roe = [0.180, 0.249, 0.077, 0.107]
for cc, v in zip(HIST, co_yld): put(ws, f'{cc}41', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_cob): put(ws, f'{cc}42', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_spr): put(ws, f'{cc}43', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_nim): put(ws, f'{cc}44', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_cti): put(ws, f'{cc}45', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_ccb): put(ws, f'{cc}46', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_roa): put(ws, f'{cc}47', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_roe): put(ws, f'{cc}48', v, numfmt=PCTFMT)
note(ws, 50, 'Source: Q1FY27 PPT "10-Year Financial Snapshot" (p17). The critical feature of the record: RoE ran 18.0% '
             '(FY23A) -> 24.9% (FY24A) -> then COLLAPSED to 7.7% (FY25A) and 10.7% (FY26A) purely on the MFI-sector credit '
             'crisis - credit cost 2.1% of AUM (FY24A) -> 7.7% (FY25A) -> 6.7% (FY26A) as Karnataka Ordinance + MFIN '
             'guardrails + borrower over-leveraging drove GNPA 1.18% -> 4.76% and INR 1,968 Cr of write-offs. PPOP stayed '
             'intact throughout (INR 2,391 -> 2,638 -> 2,809 Cr) - the entire hit was below PPOP. Cross-cycle 10-yr '
             'averages (deck): AUM growth 29%, RoA 3.4%, RoE 13.9%. Q1FY27 = sharp normalisation: NIM 14.4%, credit cost '
             '0.72% non-annualised, RoE 24.4% annualised / 16.0% TTM.')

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

section(ws, 57, '6. Subsidiary Snapshot (memo)')
label(ws, 58, 'Consolidation status')
ws['B58'] = ('The ONLY subsidiary is CreditAccess India Foundation (CAIF) - a Section-8 not-for-profit CSR vehicle with '
             'negligible financials; no associate / JV. The FY26 Board Report "Financial Results" table shows Consolidated '
             '== Standalone to the rupee (Total income INR 60,625.37 Mn both; PAT INR 7,776.38 Mn both). Standalone is the '
             'sole modelling basis and is effectively the whole group. The MMFL (Madura Micro Finance) merger was completed '
             'and given retrospective effect from FY22 (NCLT 07-Feb-2023, appointed date 01-Apr-2020) - Goodwill INR 375.68 '
             'Cr on the standalone books; no separate MMFL entity remains.')
ws['B58'].font = f_input()
ws.column_dimensions['B'].width = 54
note(ws, 60, 'Unlike some companion models where "consolidated" bundles a real operating subsidiary (Aptus, Piramal, Tata '
             'Capital), CAGL post-MMFL-merger is a single-entity standalone lender. Standalone is the sole basis.')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}17", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}34", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}75)', 'formula')
    put(ws, f'{c}15', f'={c}76', 'formula')
    put(ws, f'{c}16', f"={c}77*'Asset Quality'!{p}5", 'formula')
    put(ws, f'{c}18', f'={c}78', 'formula')
    put(ws, f'{c}19', f'={c}79*BS!{p}25', 'formula')
    put(ws, f'{c}32', f'={c}80*{c}24', 'formula', bold=True)
    put(ws, f'{c}36', f'={c}24-{c}32', 'formula', bold=True)
    put(ws, f'{c}37', f'={c}36', 'formula')
    put(ws, f'{c}40', f"={c}81*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}44', f'={c}36-{c}40', 'formula', bold=True)
    put(ws, f'{c}46', f'={c}44', 'formula')
    put(ws, f'{c}48', f'={c}82*{c}44', 'formula')
    put(ws, f'{c}49', 0, 'formula')
    put(ws, f'{c}53', f'={c}44-{c}50', 'formula', bold=True)
    put(ws, f'{c}54', f'={c}53', 'formula')
    put(ws, f'{c}58', 0, 'formula')
    put(ws, f'{c}62', f'={c}83', 'formula')
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}17', f"=IFERROR({c}16/'Asset Quality'!{p}5,\"n/a\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}20', f'=IFERROR({c}19/BS!{p}25,"n/a")', 'formula', numfmt=PCTFMT)

###############################################################################
# BS forecast formulas
###############################################################################
ws = wb['BS']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5', 'formula')
    put(ws, f'{c}6', f'={p}6+PL!{c}53-PL!{c}63', 'formula')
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
set_title(ws, 'ASSET QUALITY & PROVISIONING - STANDALONE (INR Cr)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Gross Advances, GNPA & NNPA (RBI Note "Movement of NPAs" + Ind-AS Note 7 stage tables)')
label(ws, 5, 'Gross Advances (model base = BS Loans, net-of-ECL proxy per house convention)')
label(ws, 6, 'Gross Stage 3 / GNPA (%, of gross carrying value)')
label(ws, 7, 'Net Stage 3 / NNPA (%, of net advances)')
label(ws, 8, 'Gross Stage 3 / GNPA (INR Cr) = GNPA% x Gross Advances')
label(ws, 9, 'Provision Coverage Ratio, PCR (%) = Stage-3 ECL / Gross Stage 3')
label(ws, 10, 'Stage-3 ECL Provision (INR Cr) = PCR x Gross Stage 3')
label(ws, 11, 'Net Stage 3 (INR Cr) = Gross Stage 3 - Stage-3 ECL Provision')
label(ws, 12, 'Implied NNPA % check = Net Stage 3 / (Gross Advances - Stage-3 ECL)')
label(ws, 13, 'Memo: Gross carrying value of on-book loans (actual, ex-ECL) - hist. tie')
for c in ALLC:
    put(ws, f'{c}5', f'=+BS!{c}20', 'formula')
    put(ws, f'{c}8', f'={c}6*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}9*{c}8', 'formula')
    put(ws, f'{c}11', f'={c}8-{c}10', 'formula')
    put(ws, f'{c}12', f'=IFERROR({c}11/({c}5-{c}10),"n/a")', 'formula', numfmt=PCTFMT)
gnpa = [0.0122, 0.0118, 0.0479, 0.0318, 0.0220, 0.0190, 0.0170, 0.0160]
pcr  = [0.7170, 0.7100, 0.6500, 0.6580, 0.6600, 0.6700, 0.6800, 0.6800]
for c, v in zip(ALLC, gnpa): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, pcr):  put(ws, f'{c}9', v, numfmt=PCTFMT)
nnpa = [0.0035, 0.0035, 0.0177, 0.0113]
for c, v in zip(HIST, nnpa): put(ws, f'{c}7', v, numfmt=PCTFMT)
gcv  = [19391.19, 25608.40, 25583.08, 29038.31]
for c, v in zip(HIST, gcv):  put(ws, f'{c}13', v, 'formula')
for c in FCST:
    put(ws, f'{c}7', f'={c}12', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}13', f'={c}5', 'formula')
note(ws, 15, 'GNPA / NNPA from the Ind-AS Note 7 stage tables (GL + IL combined) and the RBI "Movement of NPAs" note. '
             'Stage 3 == NPA (no RBI / Ind-AS divergence - "no divergence assessed by RBI"). GNPA recognition policy: '
             'Group-Lending Stage 3 = 60+ DPD (stricter than RBI 90+); Retail-Finance / individual Stage 3 = 90+ DPD. GNPA% '
             '(Stage 3 / gross carrying): 1.22% (FY23A) -> 1.18% (FY24A) -> 4.79% (FY25A) -> 3.18% (FY26A) - the FY25 spike '
             'is THE story: the MFI-sector credit cycle (Karnataka Micro Loan Ordinance Feb-2025, MFIN Guardrails 1.0/2.0, '
             'borrower over-leveraging, election disruption, floods). GNPA INR Cr 236.4 / 302.6 / 1,225.6 / 922.3. NNPA% '
             '0.35 / 0.35 / 1.77 / 1.13. PCR (Stage-3 ECL / Stage-3 gross) a HEALTHY 65-72% - the book is UNSECURED so ECL '
             'coverage must be high (contrast the mortgage lenders structural sub-50% PCR; do NOT change). Row 5 is BS net '
             'Loans per house convention; row 13 carries the actual gross carrying value - FY25A ECL was ~5.1% of gross so '
             'net understates gross that year, but by FY26A/forecast the gap normalises to ~2-4%. FY27E-30E: GNPA 2.20% '
             '(Q1FY27 already 2.18%, PAR 90+ 1.46%, new-PAR accretion back in the normalised range from Nov-2025) -> 1.60% '
             'FY30E; PCR held ~66-68%.')

section(ws, 17, '2. Credit Cost (cross-reference to PL)')
label(ws, 18, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
label(ws, 19, 'Credit Cost (bps)')
label(ws, 20, 'Memo: Company credit cost (% of average AUM, deck basis)')
for c in ALLC:
    put(ws, f'{c}18', f'=+PL!{c}42', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}19', f'={c}18*10000', 'formula', numfmt='#,##0.0')
co_cc = [0.024, 0.021, 0.077, 0.067]
for c, v in zip(HIST, co_cc): put(ws, f'{c}20', v, numfmt=PCTFMT)
note(ws, 22, 'Credit cost (P&L impairment / average gross advances) ran 2.31% / 2.01% / 7.54% / 6.50% FY23A-26A (company '
             '"credit cost % of avg AUM" 2.4 / 2.1 / 7.7 / 6.7%). FY25A impairment INR 1,929.5 Cr and FY26A INR 1,775.4 Cr '
             'included INR 1,124 Cr and INR 1,968 Cr of write-offs respectively - the FY26 write-off was heavily '
             '"accelerated" (180+ DPD & non-paying accounts written off early to clean the balance sheet; ~INR 603 Cr '
             'accelerated in Q2FY26 alone). Impairment by stage FY26A: Stage 1&2 +INR 1,965.6 Cr, Stage 3 -INR 190.2 Cr. '
             'FY27E-30E holds 3.25% -> 2.25%: FY27 guidance is 3.0-4.0% of AUM; Q1FY27 non-annualised credit cost was '
             'already 0.72% (~2.9% annualised); the model then normalises toward the pre-crisis / 10-yr ex-crisis ~2.2-2.4% '
             'by FY30E. A revised ECL model (historical window 36 -> 120 months, 3-scenario probability weighting) and a '
             '~INR 39-41 Cr West-Asia-crisis overlay are in the FY26 base.')

section(ws, 24, '3. Ind-AS Stage 1/2/3 Detail (INR Cr; Note 7 GL + IL combined; gross carrying / ECL)')
label(ws, 25, 'Stage 1 - Gross Carrying')
label(ws, 26, 'Stage 1 - ECL Provision')
label(ws, 27, 'Stage 2 - Gross Carrying')
label(ws, 28, 'Stage 2 - ECL Provision')
label(ws, 29, 'Stage 3 - Gross Carrying')
label(ws, 30, 'Stage 3 - ECL Provision')
label(ws, 31, 'Total on-book - Gross Carrying')
label(ws, 32, 'Total on-book - ECL Provision')
label(ws, 33, 'PCR - Stage 1 (%)')
label(ws, 34, 'PCR - Stage 2 (%)')
label(ws, 35, 'PCR - Stage 3 (%)')
label(ws, 36, 'Total ECL / Gross Carrying (%, "Provisioning %")')
stg_cols = ['C', 'D', 'E']   # FY24A FY25A FY26A
s1g = [25209.47, 23877.64, 28029.13]
s1p = [234.58, 256.79, 460.30]
s2g = [96.29, 479.83, 86.93]
s2p = [53.96, 254.96, 48.62]
s3g = [302.64, 1225.61, 922.25]
s3p = [214.87, 796.88, 606.66]
tg  = [25608.40, 25583.08, 29038.31]
tp  = [503.41, 1308.63, 1115.58]
for c, v in zip(stg_cols, s1g): put(ws, f'{c}25', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, s1p): put(ws, f'{c}26', v, numfmt=NUMFMT)
for c, v in zip(stg_cols, s2g): put(ws, f'{c}27', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, s2p): put(ws, f'{c}28', v, numfmt=NUMFMT)
for c, v in zip(stg_cols, s3g): put(ws, f'{c}29', v, numfmt=NUMFMT)
for c, v in zip(stg_cols, s3p): put(ws, f'{c}30', v, numfmt=NUMFMT)
for c, v in zip(stg_cols, tg):  put(ws, f'{c}31', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, tp):  put(ws, f'{c}32', v, numfmt=NUMFMT)
for c in stg_cols:
    put(ws, f'{c}33', f'=IFERROR({c}26/{c}25,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'=IFERROR({c}28/{c}27,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}35', f'=IFERROR({c}30/{c}29,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'=IFERROR({c}32/{c}31,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 38, 'Stage split from AR2024 (FY24) / AR2026 (FY25, FY26) Note 7 (Group Lending + Individual Lending tables '
             'summed). Stage 2 ballooned FY25A (INR 480 Cr, 1.9% of book) then fell back FY26A (INR 87 Cr) as accounts '
             'rolled to Stage 3 / were written off. ECL coverage by stage FY26A: S1 1.64% / S2 55.9% / S3 65.8% (deck '
             'Q4FY26 1.63 / 55.6 / 65.4; Q1FY27 1.63 / 57.4 / 65.4, total 3.20%). Stage-1 ECL % more than doubled '
             'FY24A->FY26A (0.93% -> 1.64%) - management flags this as "the highest Stage-1 provisioning in the industry", a '
             'deliberate forward-looking overlay. Reference detail - the forecast stage build is driven off the GNPA%/PCR '
             'rows 6/9 above, not rolled forward from this table.')

section(ws, 40, '4. Movement of Gross & Net NPA (INR Cr; AR2026 RBI Note)')
label(ws, 41, 'Gross NPA - opening / additions / reductions / closing (FY26A)')
label(ws, 42, 'Net NPA - opening / additions(net) / reductions / closing (FY26A)')
label(ws, 43, 'Stage-3 provision - opening / made / write-off & write-back / closing (FY26A)')
label(ws, 44, 'Write-offs for the year (INR Cr): FY23A / FY24A / FY25A / FY26A')
ws['B41'] = '1,225.60  /  1,804.97  /  (2,108.32)  /  922.25'; ws['B41'].font = f_input()
ws['B42'] = '428.72  /  (204.47)  /  (91.33)  /  315.58'; ws['B42'].font = f_input()
ws['B43'] = '796.87  /  2,009.44  /  (2,199.65)  /  606.66'; ws['B43'].font = f_input()
ws['B44'] = '586.97  /  296.20  /  1,124.29  /  1,968.45'; ws['B44'].font = f_input()
ws.column_dimensions['B'].width = 50
note(ws, 46, 'RBI "Movement of NPAs" note (INR Cr). FY26A gross-NPA additions INR 1,804.97 Cr against reductions INR '
             '2,108.32 Cr (incl. write-offs INR 1,968.45 Cr) took closing gross NPA down to INR 922.25 Cr (4.79% -> 3.18%). '
             'Net NPA INR 315.58 Cr (1.13%). Write-offs stepped up 4x FY24A->FY25A and again FY25A->FY26A on the accelerated '
             'write-off policy. ~19 lakh borrowers written off cumulatively FY21-FY26. No gold loans, no loans against '
             'shares. Restructured book Q1FY27 ~INR 200 Cr (0.7% of portfolio), provisioned at 40%.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI, NBFC-MFI) - FY25A/FY26A DISCLOSED, FY23A/FY24A DERIVED')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base')
label(ws, 5, 'Tier I Capital (INR Cr) - disclosed FY25A/FY26A / derived FY23A/FY24A')
label(ws, 6, 'Tier II Capital (INR Cr) - provision-based; no sub / perpetual debt at FY26A')
label(ws, 7, 'Total Capital (INR Cr)', bold=True)
label(ws, 9, 'Forecast: Tier II Capital (% of RWA)')
hist_t1 = [4440.0, 5722.0, 6093.40, 6789.02]
hist_t2 = [173.0, 229.0, 237.21, 222.96]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
t2_pct = [0.008, 0.008, 0.008, 0.008]
for c, v in zip(FCST, t2_pct): put(ws, f'{c}9', v, numfmt=PCTFMT)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}53-PL!{c}63', 'formula')
    put(ws, f'{c}6', f'={c}9*{c}16', 'formula')
note(ws, 11, 'CAGL discloses the FULL capital set only for FY25A/FY26A (AR2026 Note 49(x) analytical ratios): Tier I '
             'capital / RWA / Tier II capital = 6,093.40 / 24,899.20 / 237.21 (FY25A) and 6,789.02 / 28,736.21 / 222.96 '
             '(FY26A). The FY23A/FY24A ARs disclose only the %s (CRAR 23.58% / 23.13%; Tier I 22.69% / 22.24%; Tier II '
             '0.89% / 0.90%) so RWA is derived at ~0.89x Total Assets and Tier I / Tier II back-solved - the model row 24 '
             'reproduces the reported CRAR (row 26) to <5 bps every year. Tier II is provision-based (Stage 1&2 ECL '
             'eligible up to 1.25% of RWA); subordinated liabilities were redeemed to nil by FY26A. FY27E-30E: Tier I rolls '
             'prior + PAT (NIL dividend); Tier II held at 0.80% of RWA. NO equity raise modelled (management: internal '
             'accruals fund the INR 50,000 Cr AUM by CY2028 target; net worth compounded 20% CAGR FY20->Q1FY27, 86% from '
             'internal accruals).')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (INR Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x) - disclosed-implied (hist) / forecast input')
label(ws, 16, 'Risk Weighted Assets (INR Cr) - disclosed (FY25A/FY26A) / derived (else)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
rep_rwa = [19563.0, 25730.0, 24899.20, 28736.21]
for c, v in zip(HIST, rep_rwa): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}25', 'formula')
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.90, 0.90, 0.90, 0.90]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in HIST:
    put(ws, f'{c}15', f'={c}16/{c}14', 'formula', numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 19, 'RWA (INR Cr): FY23A 19,563 (derived) / FY24A 25,730 (derived) / FY25A 24,899 (disclosed) / FY26A 28,736 '
             '(disclosed). RWA / Total Assets is stable ~0.89-0.90x - the microfinance book carries ~100% risk weight and '
             'is ~87% of assets. FY27E-30E holds 0.90x.')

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
rep_crar = [0.2358, 0.2313, 0.2543, 0.2441]
for c, v in zip(HIST, rep_crar): put(ws, f'{c}26', v, numfmt=PCTFMT)
note(ws, 27, 'Historical CRAR (23.58 / 23.13 / 25.43 / 24.41% FY23A-26A - row 26, audited) is reproduced by row 24 to <5 '
             'bps. CRAR ROSE through the crisis (23.1% FY24A -> 25.4% FY25A) because the book SHRANK in FY25 (AUM -2.9%, '
             'RWA growth stalled) while retained profit still added capital; FY26A eased to 24.4% as growth resumed. '
             'FY27E-30E: CRAR HOLDS in the mid-20s% (24-26%, broadly flat to slightly rising) - with NIL dividend a ~19% RoE compounds Tier-I almost as fast as the ~20% RWA '
             'growth, so no raise is needed (matches management: "no additional capital required for the CY2028 AUM '
             'target"). Raising the Net-Advances growth (BS row 49) toward the top of the 20-25% guidance, or a future '
             'dividend initiation, is the scenario that would pull CRAR toward ~19-20% and eventually force a raise; a '
             'slower / lower-RoE clean-up would do the same.')

section(ws, 29, '4. Q1FY27A Reference (quarter ended 30-Jun-2026, standalone) [Q1FY27 PPT / call]')
label(ws, 30, 'Total Equity - standalone (INR Cr)')
label(ws, 31, 'Gross Debt / Equity (x)')
label(ws, 32, 'CRAR (%) / Tier I (%)')
label(ws, 33, 'Liquidity: C&CE (INR Cr) / undrawn sanctions / pipeline')
put(ws, 'B30', 8346.6, numfmt=NUMFMT0); put(ws, 'B31', 3.0, numfmt=XRAT)
ws['B32'] = '24.9% / 24.2%'; ws['B32'].font = f_input()
ws['B33'] = 'INR 3,536 Cr (10.4% of assets) / INR 2,993 Cr / INR 9,440 Cr'; ws['B33'].font = f_input()
note(ws, 34, 'Reference only [Q1FY27 PPT / call, 24-Jul-2026]. Total equity INR 8,347 Cr (Jun-26; +20% CAGR from INR 2,734 '
             'Cr FY20, 86% internal accruals). Gross D/E 3.0x. CRAR 24.9% (Tier I 24.2%). Private NCD INR 425 Cr issued in '
             'Q1FY27. Management: "no additional capital is required to achieve the INR 50,000 Cr AUM target by CY2028 - '
             'growth can be augmented using internal equity."')

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))
def da_prev(c): return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'STANDALONE GROSS AUM BUILD (INR Cr) + FRANCHISE METRICS')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. Gross AUM Roll-Forward')
label(ws, 5, 'On-Book Net Advances (INR Cr, = BS Loans)')
label(ws, 6, 'AUM-vs-BS gap (= ECL allowance + off-BS DA/securitisation sold portion) (INR Cr)')
label(ws, 7, 'Gross AUM (= gross on-book loan portfolio + off-BS pool)', bold=True)
label(ws, 8, 'Average Gross AUM (INR Cr)')
label(ws, 9, 'Gross AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 27922.73)
put(ws, 'B6', 1667.27)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.15, 0.13, 0.12, 0.11]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}20', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances INR 27,922.73 Cr (BS Loans); the INR 1,667.27 Cr "gap" = ECL allowance '
             'on loans (INR 1,115.58 Cr) + off-BS Direct-Assignment sold portion + securitisation sold portion, '
             'reconciling to the disclosed Gross AUM of INR 29,590 Cr FY26A. FY27E-30E: on-book from the BS build; the gap '
             'grows ~11-15%/yr with the book and the ECL coverage. Row 7 feeds the Executive Summary AUM line and the '
             '20-25%-AUM-growth guidance check - the model reaches ~INR 50,000 Cr Gross AUM around FY29E, close to the '
             'management "INR 50,000 Cr by CY2028" ambition.')

section(ws, 13, '2. Franchise & Volume Metrics (standalone, as disclosed)')
label(ws, 14, 'Disbursements (INR Cr)')
label(ws, 15, 'Disbursements Growth (%, YoY)')
label(ws, 16, 'Branch Network (nos.)')
label(ws, 17, 'Districts (nos.)')
label(ws, 18, "Borrowers ('000)")
label(ws, 19, 'Employees (nos.)')
label(ws, 20, 'Loan Officers (nos.)')
label(ws, 21, 'Gross AUM / Branch (INR Cr)')
disb    = [24859, 30000, 36000, 42500, 49500]
disb_g  = [None, 0.207, 0.20, 0.18, 0.165]
branch  = [2236, 2340, 2450, 2560, 2670]
dist    = [451, 465, 480, 495, 510]
borr    = [4418, 4700, 5050, 5400, 5750]
emp     = [21941, 23000, 24200, 25400, 26600]
lo      = [14470, 15200, 16000, 16800, 17600]
for c, v in zip(DA_ALL, disb):   put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, disb_g):
    if v is not None: put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(DA_ALL, branch): put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, dist):   put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, borr):   put(ws, f'{c}18', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, emp):    put(ws, f'{c}19', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, lo):     put(ws, f'{c}20', v, numfmt=NUMFMT0)
for c in DA_ALL:
    put(ws, f'{c}21', f'={c}7/{c}16', 'formula', numfmt=NUMFMT)
note(ws, 23, 'FY26A actuals: disbursements INR 24,859 Cr (+24% YoY - the FY26 rebound after FY25 fell -13%), 2,236 branches '
             '(2,276 Q1FY27), 451 districts across 16 states + 1 UT, 44.18 lakh borrowers (DOWN from 49.18 lakh FY24A - the '
             'crisis-year deleveraging / write-off of ~19 lakh borrowers FY21-26; Q1FY27 44.51 lakh, +2.5 lakh added, 35% '
             'new-to-credit), 21,941 employees (21,981 Q1FY27), 14,470 loan officers. FY27E-30E: disbursements +21% FY27E '
             'then +16-20%/yr (Q1FY27 INR 6,107 Cr, +11.9% YoY); ~1 lakh borrowers added/month; branch adds ~110/yr '
             '(2,236 -> ~2,670 by FY30E). Borrower count recovers to ~57.5 lakh by FY30E as retention + NTC additions '
             'compound.')

section(ws, 25, '3. Memo: Annual History (INR Cr) [Q1FY27 PPT p17 "10-Year Financial Snapshot"]')
ws['B26'] = 'FY22A'; ws['C26'] = 'FY23A'; ws['D26'] = 'FY24A'; ws['E26'] = 'FY25A'; ws['F26'] = 'FY26A'
for cc in ['B26', 'C26', 'D26', 'E26', 'F26']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 27, 'Disbursements (INR Cr)')
label(ws, 28, 'Gross AUM (INR Cr)')
label(ws, 29, 'Borrowers (000)')
label(ws, 30, 'Branches (nos.)')
label(ws, 31, 'PAT - standalone (INR Cr)')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [15466, 18539, 23134, 20037, 24859]): put(ws, f'{cc}27', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [16599, 21031, 26714, 25948, 29590]): put(ws, f'{cc}28', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [3824, 4264, 4918, 4694, 4418]): put(ws, f'{cc}29', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [1635, 1786, 1967, 2063, 2236]): put(ws, f'{cc}30', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [353, 826, 1446, 531, 778]): put(ws, f'{cc}31', v, numfmt=NUMFMT0)
note(ws, 33, 'Gross AUM 4-yr CAGR (FY22A-26A) ~15.5% (INR 16,599 -> 29,590 Cr) - dragged by the FY25 CONTRACTION (-2.9%, '
             'the only down year in a decade). 10-yr AUM CAGR 28.6%. PAT went INR 826 -> 1,446 -> 531 -> 778 Cr (the FY25 '
             'crisis). FY22A-FY25A from the Q1FY27 PPT 10-year snapshot; FY26A from AR2026 + the Q1FY27 deck.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - CREDITACCESS GRAMEEN (INR Cr) - company investor-deck presentation basis')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 investor PPTs, "P&L Statement" pages [Data Extract Section 7]. The company P&L grouping '
            'here differs slightly from the audited standalone PL tab - deck "NII" = Interest income - Finance cost (excl. '
            'assignment), and bad-debt recovery is netted differently - so this tab will NOT foot exactly to the statutory '
            'PL tab. Carried as-disclosed for trend visibility. Q1FY27 figures are non-annualised. NO exceptional items in '
            'any quarter (Q3FY26 carried a ~INR 18 Cr one-time labour-code opex hit).')

qd = {
 6:  ('Gross AUM (INR Cr)', [26055, 25904, 26566, 29590, 30319]),
 7:  ('Interest Income (deck)', [1388.1, 1414.1, 1435.0, 1525.4, 1714.1]),
 8:  ('Income from Direct Assignment', [31.0, 41.3, 1.3, 0.3, -0.1]),
 9:  ('Finance Cost on Borrowings', [-482.2, -479.5, -459.3, -478.1, -550.0]),
 10: ('Net Interest Income (deck)', [937.0, 975.9, 976.9, 1047.7, 1164.0]),
 11: ('Non-Interest & Other Income', [44.5, 53.5, 55.0, 72.9, 70.4]),
 12: ('Total Net Income (deck)', [981.5, 1029.5, 1032.0, 1120.5, 1234.4]),
 13: ('Operating Expenses (employee + other + dep)', [328.5, 334.7, 351.5, 340.2, 361.8]),
 14: ('Pre-Provisioning Operating Profit', [653.0, 694.8, 680.5, 780.3, 872.5]),
 15: ('Impairment of Financial Instruments', [571.9, 525.7, 342.6, 335.3, 212.5]),
 16: ('Profit Before Tax', [81.1, 169.2, 337.9, 445.0, 660.0]),
 17: ('Total Tax Expense', [20.9, 43.3, 85.8, 105.4, 166.6]),
 18: ('Profit After Tax', [60.2, 125.8, 252.1, 339.5, 493.4]),
 19: ('Portfolio Yield (%)', [0.203, 0.207, 0.210, 0.212, 0.218]),
 20: ('Cost of Borrowings (%, Wgtd avg)', [0.097, 0.096, 0.094, 0.092, 0.092]),
 21: ('Interest Spread (%)', [0.106, 0.111, 0.116, 0.120, 0.126]),
 22: ('NIM (%)', [0.128, 0.133, 0.139, 0.142, 0.144]),
 23: ('Cost / Income (%, deck)', [0.335, 0.325, 0.341, 0.304, 0.293]),
 24: ('Opex / GLP (%)', [0.051, 0.052, 0.054, 0.048, 0.048]),
 25: ('GNPA (%) (GL 60+ / RF 90+)', [0.0470, 0.0365, 0.0404, 0.0317, 0.0218]),
 26: ('Provisioning / ECL (%)', [0.0462, 0.0406, 0.0426, 0.0381, 0.0320]),
 27: ('PAR 90+ (%)', [0.0329, 0.0250, 0.0260, 0.0230, 0.0146]),
 28: ('NNPA (%)', [0.0170, 0.0126, 0.0160, 0.0113, 0.0076]),
 29: ('Credit Cost (%, non-annualised)', [0.0223, 0.0207, 0.0134, 0.0121, 0.0072]),
 30: ('CRAR (%)', [0.255, 0.261, 0.264, 0.244, 0.249]),
 31: ('Total Equity (INR Cr)', [7021.7, 7164.4, 7439.5, 7842.2, 8346.6]),
 32: ('Gross Debt / Equity (x)', [2.9, 2.8, 2.8, 3.0, 3.0]),
 33: ('RoAA (%, annualised quarter)', [0.009, 0.018, 0.035, 0.044, 0.059]),
 34: ('RoE (%, annualised quarter)', [0.034, 0.071, 0.138, 0.178, 0.244]),
 35: ('Disbursements (INR Cr)', [8313, 5458, 5322, 5767, 6107]),
 36: ("Borrowers ('000)", [4562, 4440, 4401, 4418, 4451]),
 37: ('Branches (nos.)', [2114, 2209, 2222, 2236, 2276]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None:
            continue
        if r in list(range(19, 35)):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT if r < 31 or r in (33, 34) else XRAT)
        elif r == 32:
            put(ws, f'{c}{r}', v, numfmt=XRAT)
        else:
            put(ws, f'{c}{r}', v, numfmt=NUMFMT)
ws.column_dimensions['A'].width = 52
note(ws, 39, 'The quarterly shape is the whole thesis in miniature: PAT climbed from INR 60 Cr (Q1FY26) to INR 493 Cr '
             '(Q1FY27) - an 8x recovery in five quarters - almost entirely on the impairment line (INR 572 Cr -> INR 213 '
             'Cr) as the FY25 MFI credit cycle worked through. PPOP was steady-to-up throughout (INR 653 -> 873 Cr). NIM '
             'expanded 12.8% -> 14.4% on lower interest reversals + a higher earning-book share; spread 10.6% -> 12.6%; CoB '
             'eased 9.7% -> 9.2%. GNPA 4.70% -> 2.18%, PAR 90+ 3.29% -> 1.46%, credit cost 2.23% -> 0.72% (non-annualised). '
             'CRAR 24.9%, D/E 3.0x, equity INR 8,347 Cr. This Q1FY27 run-rate (RoE 24.4% annualised / 16.0% TTM) is the '
             'basis for the FY27 guidance and the model forecast.')

###############################################################################
# Ratios sheet  (INR Mn = INR Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'CREDITACCESS GRAMEEN - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 1200
ws['A3'] = 'CMP (INR)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute INR figures on THIS TAB ONLY are in INR MILLION (Mn) = INR Crore x 10 - every other tab '
            'is in INR Crore. Percentages, x-ratios and per-share (INR) values are unaffected. CMP (B3) is a manual '
            'reference price - not in any filing; edit for a live quote. It is preserved automatically across model '
            'rebuilds.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (INR Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Net Total Income', 24), 12: ('Total Operating Expenditure', 32),
         13: ('Pre-Provisioning Operating Profit (PPOP)', 36),
         14: ('Impairment (Net)', 40), 15: ('Profit Before Tax', 44),
         16: ('Tax', 50), 17: ('Profit After Tax (PAT)', 53)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}21*10', 'formula')

section(ws, 19, 'Balance Sheet (INR Mn)')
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
label(ws, 62, 'Stage-3 ECL Provision (INR Mn)')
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
    put(ws, f'{c}73', f"=+PL!{c}34", 'formula', numfmt=PCTFMT)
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
for lab, r in [('Net Profit (INR Mn)', 85), ('Shares in Issue (Mn, FV INR 10)', 86), ('EPS (INR)', 87),
               ('EPS Growth (%)', 88), ('PE (x)', 89), ('Book Value per Share (INR)', 90), ('P/BV (x)', 91),
               ('Adj Book Value (INR/sh) = (Net Worth - Net Stage 3) / Shares', 92), ('P/ABV (x)', 93),
               ('ROAA (%) = PAT / Average Total Assets', 94), ('ROAE (%) = PAT / Average Net Worth', 95),
               ('Dividend Per Share (INR)', 96), ('Dividend Yield (%)', 97)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}85', f'={c}17', 'formula')
    put(ws, f'{c}86', f'=+BS!{c}10*10', 'formula')
    put(ws, f'{c}87', f'=+PL!{c}68', 'formula')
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
    put(ws, f'{c}96', f'=+PL!{c}62', 'formula')
    put(ws, f'{c}97', f'=IF(ISNUMBER($B$3),{c}96/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 99, 'CMP (B3) is a manual reference price (not a filed source). Enter a live quote for PE / P-BV / P-ABV. EPS '
             'ties as-reported basic (INR 52.04 / 90.88 / 33.32 / 48.63 FY23A-26A - FV INR 10, no split). Book Value per '
             'Share FY26A = INR 490 (net worth INR 7,842.22 Cr / 16.02 Cr shares). ROAE ties close to the company-reported '
             'RoE (18.0 / 24.9 / 7.7 / 10.7% FY23A-26A). Dividend yield is NIL every year (CAGL has never paid a '
             'dividend). The FY24A EPS of INR 90.88 and the FY25A collapse to INR 33.32 frame the crisis.')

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
note(ws, 114, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. ROAA ~4.2% (FY23A) -> ~5.6% (FY24A) -> COLLAPSED to ~1.9% '
              '(FY25A) on the credit-cost spike -> ~2.7% (FY26A); leverage (avg assets / avg equity) ~4.0-4.3x. The FY27+ '
              'thesis: credit cost normalises (Impairment line 107 falls from ~6.4% of assets FY26A toward ~1.9% by FY30E) '
              'so ROAA rebuilds to ~4.0-4.5% (guidance 4.0-4.8% FY27; cross-cycle 4.5%) and ROAE to the high-teens '
              '(guidance 16-20%; cross-cycle 18-20%). FY23A (col B) uses closing balances only (no FY22A average base on '
              'this tab).')

section(ws, 116, 'Reference - FY27 Guidance & Strategy (Q1FY27 PPT p13 + call 24-Jul-2026)')
label(ws, 117, 'AUM Growth')
label(ws, 118, 'NIM / Yield / Cost of Borrowings')
label(ws, 119, 'Asset Quality / Credit Cost')
label(ws, 120, 'Cost / Capital')
label(ws, 121, 'Strategy')
ref = {
 117: 'FY27 AUM growth 20.0%-25.0%. Medium-term INR 50,000 Cr Gross AUM by CY2028 (not yet changed - observing one more '
      'quarter). No additional capital needed - internal accruals. Q1FY27 AUM INR 30,319 Cr (+16.4% YoY, +2.5% QoQ); '
      'disbursement INR 6,107 Cr (+11.9% YoY). ~1 lakh new borrowers/month (35% new-to-credit).',
 118: 'FY27 NIM guidance 12.8%-13.2% (Q1FY27 14.4% - elevated on low interest reversals; expected to settle lower). Yields '
      'stable at current levels near-term; a ~50 bps lending-rate cut planned for H2FY27 (Q3/Q4) plus further gradual 50 bps '
      'cuts, passed to customers if credit-cost trends hold. CoB largely stable, +10-15 bps possible from longer-tenure ECB '
      '(foreign borrowings 23.9% of the mix).',
 119: 'FY27 credit cost 3.0%-4.0% of AUM (Q1FY27 non-annualised 0.72% ~ 2.9% annualised; if it settles ~3%, a 13.0-13.5% '
      'NIM suffices). GNPA 2.18% Q1FY27, PAR 90+ 1.46%, new-PAR accretion back in the normalised range since Nov-2025. '
      'Revised ECL model (36 -> 120-month history, 3-scenario weighting); ~INR 41 Cr West-Asia overlay. Restructured book '
      '~INR 200 Cr (0.7%), provisioned 40%.',
 120: 'FY27 Cost-to-Income 33.0%-35.0% (Q1FY27 29.3%). CRAR 24.9% (Tier I 24.2%) vs 15% RBI minimum - NO equity raise '
      'contemplated. Gross D/E 3.0x. NIL dividend (100% retention). Cross-cycle profitability target RoA 4.5% / RoE '
      '18%-20% (Q1FY27 RoA 5.9% ann. / 4.0% TTM; RoE 24.4% ann. / 16.0% TTM).',
 121: 'Deliberately scaling the Retail Finance book (individual, incl. secured / mortgage) - 20.6% of AUM Q1FY27, +250 bps '
      'QoQ - by graduating high-vintage customers; RF ROEs "not lower" than MFI (lower opex + credit cost offset a lower '
      'rate). Grameen Mahi customer app: 15.4 lakh active users (34.5% of borrowers). MFIN-guardrail-serviceable portfolio '
      '95.2% (Mar-26 vs 87.8% a year earlier).',
}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 52
note(ws, 123, 'The FY27E-30E drivers are calibrated to this guidance plus CAGL FY23A-26A ratio history. Model FY27E output '
              '(see Executive Summary): net-advances growth 23%, blended yield ~22.5% (model net-book basis), implied '
              'spread ~13.8%, credit cost 3.25% (of avg gross advances), Cost/NTI ~34%, RoAA ~4.6%, RoE ~19%, EPS ~INR 103; '
              'CRAR holds ~24-26% throughout (a ~19% RoE at NIL payout self-funds RWA growth). KEY JUDGEMENT: the RoE '
              'rebuild to the high-teens is driven '
              'by CREDIT-COST NORMALISATION (6.5% -> 3.25% -> 2.25% of avg gross advances), NOT by margin (NIM held ~13%) '
              'or by leverage (D/E only drifts 3.0x -> ~3.3x; CRAR holds ~24-26% - a ~19% RoE at zero payout self-funds the '
              'growth). If the clean-up is slower - the FY25 episode shows MFI credit cost can spike to 7-8% in a single '
              'year - RoE stays sub-15%. PL row 81 (credit cost) and Asset '
              'Quality rows 6/9 (GNPA% / PCR) are the primary scenario levers; BS row 49 (advances growth) and row 50 '
              '(borrowings multiple) drive the capital / leverage path.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'CREDITACCESS GRAMEEN LTD - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for CreditAccess Grameen Ltd (NSE: CREDITACC / BSE: 541770; '
            'promoter CreditAccess India B.V. 66.24%), mirroring the structure and methodology of the companion Northern '
            'Arc, Manappuram, Sundaram, Muthoot, Bajaj Finance, Cholamandalam, PNB Housing, L&T Finance, M&M Financial, '
            'IIFL, India Shelter, Aadhar, Aptus, Aavas, Piramal, Bajaj Housing, Five-Star and Tata Capital models. Built '
            'from the FY2021-FY2026 Annual Reports (standalone Ind-AS + RBI Master-Direction notes), the Q1FY26-Q1FY27 '
            'investor PPTs and the Q1FY27 earnings-call summary (24-Jul-2026) - all local source PDFs. See '
            'CAGL_Financial_Data_Extract.md for full sourcing. CAGL reports in INR Crore; every tab here is INR Crore '
            '(Ratios tab: INR Million). STANDALONE is the SOLE basis - the only subsidiary is the Section-8 non-profit '
            'CAIF; Consolidated == Standalone to the rupee. The MMFL merger was given retrospective effect from FY22, so '
            'the whole FY22A-FY26A window is one consistent entity. FY27E-30E drivers are calibrated to the Q1FY27 '
            'guidance + FY23A-26A ratio history.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR2026 + Q1FY27 PPT / call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 50
guid = {
 7:  ('Business', 'The LARGEST NBFC-MFI in India (16.8% of NBFC-MFI GLP, 7.3% of the whole microfinance industry, '
      'Mar-2026). Non-deposit-taking, systemically important. Classical Grameen JLG + SHG group model (weekly / bi-weekly '
      'Kendra collections) plus a fast-scaling Retail Finance (individual, incl. secured / mortgage) book. 2,236 branches '
      '(2,276 Q1FY27) across 16 states + 1 UT, 451 districts; rural 87% of borrowers. ~44.5 lakh active borrowers. Listed '
      'Aug-2018. Grameen Mahi customer app 15.4 lakh active users.'),
 8:  ('Credit Rating', 'CRISIL AA- (Stable) / ICRA AA- (Stable) / India Ratings AA- (Stable) long-term - the highest '
      'standalone rating in the microfinance industry; CareEdge Global BB- (Stable) on the foreign NCD; M-CRIL M1C1 '
      '(highest MFI grade).'),
 9:  ('AUM', 'Gross AUM INR 29,590 Cr FY26A (+14.0% YoY - a rebound after FY25 CONTRACTED -2.9%, the only down year in a '
      'decade). Q1FY27 INR 30,319 Cr (+16.4% YoY). On-book net advances INR 27,922.7 Cr. 4-yr AUM CAGR ~15.5% (10-yr '
      '28.6%). Guidance: FY27 AUM growth 20-25%; medium-term INR 50,000 Cr by CY2028.'),
 10: ('Q1FY27 momentum', 'PAT INR 493 Cr in the quarter (vs INR 60 Cr Q1FY26 - an 8x recovery in 5 quarters); NIM 14.4%; '
      'spread 12.6%; RoA 5.9% ann. / 4.0% TTM; RoE 24.4% ann. / 16.0% TTM. GNPA 2.18% (from 4.70% Q1FY26), PAR 90+ 1.46%, '
      'NNPA 0.76%, credit cost 0.72% non-annualised. CRAR 24.9%, equity INR 8,347 Cr, D/E 3.0x.'),
 11: ('Asset Quality', 'GNPA 3.18% FY26A (4.79% FY25A; 1.18% FY24A) - THE story: the FY25 MFI-sector credit cycle '
      '(Karnataka Micro Loan Ordinance Feb-2025, MFIN Guardrails, borrower over-leveraging, floods). NNPA 1.13% FY26A. '
      'PCR - Stage 3 65.8% (healthy - the book is UNSECURED). Credit cost 6.5% of avg gross advances FY26A (7.5% FY25A); '
      'FY26 write-offs INR 1,968 Cr (heavily accelerated). ~19 lakh borrowers written off FY21-26. Q1FY27 sharply '
      'normalising - "asset quality trends among the best in the industry".'),
 12: ('Profitability (FY26A)', 'Standalone PAT INR 777.64 Cr (+46% YoY off the depressed FY25 base of INR 531 Cr; still '
      '-46% below the FY24 peak of INR 1,446 Cr). PPOP INR 2,808.60 Cr (+6.5% YoY - the operating engine was INTACT '
      'throughout the crisis; the entire hit was below PPOP). Company NIM 13.4%; RoA 2.7%; RoE 10.7%. Cost-to-Income 32.5%.'),
 13: ('Capital', 'Standalone CRAR 24.41% Mar-26 (Tier I 23.63%; Tier II 0.78%) vs 15% RBI minimum. CRAR actually ROSE '
      'through the crisis (23.1% FY24A -> 25.4% FY25A) as the book shrank. Gross D/E 3.0x. NO equity raise since the '
      'Aug-2021 QIP - management: internal accruals fund the CY2028 AUM target.'),
 14: ('Dividend', 'NIL every year - CAGL has NEVER paid a dividend ("substantial funding required for long-term growth" - '
      '100% retention). Modelled DPS INR 0.00 throughout FY27E-30E; a future initiation would slow the net-worth '
      'compounding / capital build.'),
 15: ('Group / Promoter', 'Promoter CreditAccess India B.V. (Netherlands) 66.24% (Jun-2026). The ONLY subsidiary is '
      'CreditAccess India Foundation (Section-8 not-for-profit, CSR) - Consolidated == Standalone to the rupee. Madura '
      'Micro Finance (MMFL) was merged in (retrospective from FY22); Goodwill INR 375.68 Cr on the standalone books.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Net Total Income (INR Cr)', 'PL', 24), 20: ('PPOP (INR Cr)', 'PL', 36),
          21: ('PAT (INR Cr)', 'PL', 53),
          22: ('Net Worth (INR Cr)', 'BS', 7), 23: ('Total Assets (INR Cr)', 'BS', 25),
          24: ('Net Advances (INR Cr)', 'BS', 20)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 25, 'Gross AUM (INR Cr)')
label(ws, 26, 'ROAE / RoE (%)')
label(ws, 27, 'ROAA / RoA (%, on avg total assets)')
label(ws, 28, 'NIM (%, NII / avg interest-earning assets)')
label(ws, 29, 'Gross Stage 3 / GNPA (%)')
label(ws, 30, 'Credit Cost (%, of avg gross advances)')
label(ws, 31, 'CRAR (%)')
label(ws, 32, 'EPS (INR)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D'], [21031, 26714, 25948]):
    put(ws, f'{c}25', v, numfmt=NUMFMT0)
for c in ALLC:
    if c == 'E':
        put(ws, f'{c}25', "='Disbursement-AUM'!B7", 'formula')
    elif c in FCST:
        put(ws, f'{c}25', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula')
    put(ws, f'{c}26', f'=+Ratios!{c}95', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=+Ratios!{c}94', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=+Ratios!{c}69', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f"=+'Asset Quality'!{c}6", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Asset Quality'!{c}18", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f"=+'Capital Adequacy'!{c}24", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=+Ratios!{c}87', 'formula', bold=True)

section(ws, 34, '3. Tab Map')
tabmap = {
 35: ('Ratios', 'Full ratio suite (INR Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table '
      '(enter CMP), Du Pont, FY27 guidance reference block.'),
 36: ('Segment Profile', 'CAGL reports ONE Ind AS 108 segment - product/borrower mix memo, blended-yield build and '
      'two-bucket cost-of-funds build (the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E), '
      'company 10-year operating-parameter table, subsidiary snapshot.'),
 37: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited (every line hardcoded; computed-vs-reported memo rows) + '
      'FY27E-30E forecast. NO exceptional items. Model NTI & PPOP tie EXACTLY to the company deck.'),
 38: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year) + '
      'borrowing-mix / market-reference memos. Ties line-for-line to reported Total Assets.'),
 39: ('Disbursement-AUM', 'Gross AUM build (on-book + off-BS pool), franchise & volume metrics, 10-year annual history. '
      'Feeds the 20-25%-AUM-growth guidance check; reaches ~INR 50,000 Cr around FY29E.'),
 40: ('Quarterly', 'Q1FY26-Q1FY27 quarterly trend, company deck P&L basis (will NOT foot exactly to the statutory PL '
      'tab). The 8x PAT recovery in 5 quarters is documented here.'),
 41: ('Asset Quality', 'GNPA/NNPA/PCR build off BS Loans; FY24A-26A Ind-AS Stage 1/2/3 table; NPA movement memo. The '
      'FY25 MFI credit crisis + FY26/Q1FY27 recovery is documented here. PCR ~65-72% (unsecured book).'),
 42: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR - FY25A/FY26A disclosed absolutes, FY23A/FY24A derived from the '
      'disclosed %s. Model reproduces the reported CRAR to <5 bps; forecast Tier I = prior + PAT (NIL dividend), CRAR '
      'HOLDS ~24% as ~19% RoE compounds capital in line with ~20% RWA growth - no raise (per management).'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 45, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone actuals (every P&L '
             'line, INR Crore); every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 for all '
             'forecast years; the Capital Adequacy tab reproduces the reported CRAR to <5 bps. Every FY27E-FY30E driver is '
             'calibrated to the explicit Q1FY27 guidance (AUM 20-25%, NIM 12.8-13.2%, C/I 33-35%, credit cost 3.0-4.0%, '
             'RoA 4.0-4.8%, RoE 16-20%) and CAGL FY23A-26A history. KEY JUDGEMENT FLAGS: (1) The forecast RoE rebuild (10.7% '
             'FY26A -> high-teens FY27E-30E, cross-cycle guidance 18-20%) is driven almost entirely by CREDIT-COST '
             'NORMALISATION (impairment 6.5% -> 3.25% -> 2.25% of avg gross advances), NOT margin or leverage. The FY25 '
             'episode (credit cost 7.5% in one year, PAT -63%) shows how fast MFI credit cost can move - a slower clean-up '
             'is the main downside. (2) Karnataka is 29% of AUM and was the FY25 trigger - any repeat state-level '
             'regulatory action is the key tail risk. (3) NIL dividend / no equity raise is the company plan - at ~19% RoE '
             'and zero payout, CRAR self-sustains at ~24%; a future dividend initiation or a faster book build would pull '
             'it toward ~19-20% and eventually force a raise. (4) FY23A/FY24A capital-adequacy absolutes are DERIVED (only '
             '%s disclosed). (5) The Asset-Quality tab uses BS net Loans as the gross-advances proxy; FY25A ECL was ~5% of '
             'gross so that year net understates gross. (6) The Quarterly tab is on the deck P&L basis and will not foot '
             'to the statutory PL tab. Open once in real Excel to confirm a clean recalculation before external use.')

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
