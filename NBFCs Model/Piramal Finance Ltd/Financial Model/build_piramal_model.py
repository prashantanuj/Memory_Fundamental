# -*- coding: utf-8 -*-
"""
Builds "Piramal Finance - Financial Model.xlsx"

Mirrors the structure/mechanics of the companion Northern Arc, Manappuram, Sundaram
Finance, Muthoot Finance, Bajaj Finance, Cholamandalam, PNB Housing Finance, L&T Finance,
Aditya Birla Capital, M&M Financial, IIFL Finance, India Shelter, Aadhar Housing, Aptus
and Aavas models (9 tabs: Executive Summary, Ratios, Segment Profile, PL, BS,
Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy), adapted to Piramal
Finance Ltd's actual CONSOLIDATED disclosure set.

>>> PIRAMAL IS A MERGER CASE - READ PIRAMAL_Financial_Data_Extract.md SECTION "THE MERGER".
    Piramal Enterprises Ltd (PEL, transferor / accounting acquirer) amalgamated INTO its
    wholly-owned subsidiary Piramal Finance Ltd (ex-Piramal Capital & Housing Finance Ltd,
    ex-DHFL; legal survivor). Appointed date 01-Apr-2024, effective 16-Sep-2025, relisted
    07-Nov-2025. Reverse-acquisition + pooling-of-interests accounting. AR2026 restates
    FY25 ONLY onto the merged basis.

Modelling basis: CONSOLIDATED - PRIMARY (deliberate deviation from the house standalone
default, as with Aptus) because every piece of company guidance and every investor-deck
KPI (AUM, Growth AUM, RoAUM, AUM-to-equity, Consol NIM/PAT) is consolidated. A merged
STANDALONE memo panel is carried for FY25A/FY26A.

History columns B-E = FY23A, FY24A, FY25A, FY26A:
  * B FY23A - erstwhile PCHFL/PFL consolidated: FLAGGED PARTIAL SKELETON (AR2024 financial
    statements are scanned images with no text layer). Only net worth / cash / AUM /
    asset-quality memo populated; P&L left blank.
  * C FY24A - erstwhile Piramal Finance Ltd (ex-PCHFL) CONSOLIDATED, as originally reported
    (AR2025, Rs lakhs -> Cr). Audited, but a NARROWER perimeter (DHFL-lineage lending group
    only; excludes ~Rs 17,000 Cr of ex-PEL alternatives/associates/inv-property/DTA and the
    related P&L). NOT comparable to FY25A-FY26A. Carries the FY24 AIF regulatory-provision
    exceptional (Rs 1,657.68 Cr) that drove the reported loss.
  * D FY25A - MERGED consolidated, restated (AR2026 comparative, Rs Cr). Audited, final basis.
  * E FY26A - MERGED consolidated (AR2026, Rs Cr). Audited, final basis.
The analytical spine is FY25A -> FY26A + the FY27E-FY30E forecast. Every tab note flags
the FY24A -> FY25A basis break.

All tabs in Rs Crore EXCEPT 'Ratios' which is Rs Million (= Cr x 10).
FY27E-FY30E forecast driven off FY26A per the explicit guidance (AUM +25% FY27 / Rs 1.5 L
Cr AUM by Mar-28 / RoAUM >3% / AUM-to-equity 4.5-5.0x by Mar-28) + a modelled Rs 4,000 Cr
equity raise in FY27E (board-approved enabling resolution, Q1FY27).

The script rebuilds the ENTIRE workbook from scratch on every run; a live CMP typed into
Ratios!B3 is read back and carried forward automatically.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Piramal Finance - Financial Model.xlsx"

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
HP   = ['C', 'D', 'E']                   # P&L-populated history (FY23A P&L is blank)
FCST = ['F', 'G', 'H', 'I']             # FY27E..FY30E
ALLC = HIST + FCST
YH = ['FY23A', 'FY24A', 'FY25A', 'FY26A']
YF = ['FY27E', 'FY28E', 'FY29E', 'FY30E']
YALL = YH + YF

def prev_col(c):
    i = ALLC.index(c)
    return c if i == 0 else ALLC[i - 1]

# FY24 opening constants (Rs Cr). Two bases:
#   erstwhile PFL consol (for FY24A col C averages) and MERGED (for FY25A col D averages).
FY24_LOAN   = 48275.91                    # erstwhile PFL consol
FY24_DS     = 28714.66
FY24_BO     = 16388.32 + 450.00 + 127.23
FY24_BORTOT = FY24_DS + FY24_BO           # = 45680.21
FY24_TA     = 65858.17
FY24_NW     = 14894.70
# MERGED-basis FY24 close (AR2026 consol note 53 borrowings; loans backed out of AR2026 CF)
FY24M_LOAN   = 53600.00
FY24M_DS     = 32419.20
FY24M_BO     = 21039.50 + 25.15 + 127.23  # borrowings-other + deposits + subordinated
FY24M_BORTOT = FY24M_DS + FY24M_BO        # = 53611.08

###############################################################################
# PL sheet
###############################################################################
ws = new_sheet('PL')
set_title(ws, 'CONSOLIDATED PROFIT & LOSS - IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'CONSOLIDATED, Ind-AS. FY25A/FY26A = MERGED entity, audited (AR2026 p436). FY24A = erstwhile Piramal '
            'Finance Ltd (ex-PCHFL) consolidated AS ORIGINALLY REPORTED (AR2025 p181, Rs lakhs / 100) - a NARROWER '
            'pre-merger perimeter, NOT comparable to FY25A-FY26A (see Data Extract). FY23A P&L is BLANK (AR2024 '
            'statements are scanned images). PEL merged into PFL, appointed date 01-Apr-2024, effective 16-Sep-2025, '
            'reverse-acquisition accounting; AR2026 restates FY25 only. The FY24A->FY25A jump is a BASIS CHANGE, not '
            'organic growth. NII/NTI/PPOP/PBT/PAT are computed and cross-checked to the reported subtotals (memo rows). '
            'FY27E-FY30E every subtotal computes live.')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income (loans + treasury + FD; incl. DA upfront strip)')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Dividend Income')
label(ws, 14, 'Rental Income (investment property)')
label(ws, 15, 'Fees & Commission Income')
label(ws, 16, 'Sale of Services')
label(ws, 17, 'Other Operating Income (write-off recoveries + AIF regulatory-provision reversals)')
label(ws, 18, 'Other Income')
label(ws, 19, 'Less: Fees & Commission Expense')
label(ws, 20, 'Total Non-Interest & Other Income (net)', bold=True)
label(ws, 21, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 23, 'Net Total Income (NTI = NII + Non-Interest & Other Income)', bold=True)
label(ws, 24, 'Net Total Income Growth (%, YoY)')

section(ws, 26, '3. Operating Expenses')
label(ws, 27, 'Employee Benefits Expense')
label(ws, 28, 'Depreciation, Amortisation & Impairment')
label(ws, 29, 'Other Expenses')
label(ws, 30, 'Total Operating Expenditure', bold=True)
label(ws, 31, 'Operating Expenditure Growth (%, YoY)')
label(ws, 32, 'Cost to Net Total Income (%) = Opex / NTI')

label(ws, 34, 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', bold=True)
label(ws, 35, 'Memo: PPOP as presented in company investor deck')
label(ws, 36, 'PPOP Growth (%, YoY)')

section(ws, 38, '4. Credit, Fair-Value & Derecognition Costs (below-PPOP, deck grouping)')
label(ws, 39, 'Impairment Allowances / (Reversals) on Financial Instruments')
label(ws, 40, 'Net Loss on Fair Value Changes (treasury / legacy-AIF investment book)')
label(ws, 41, 'Net Loss on Derecognition of Financial Instruments (loan sale / OTS / write-off, net of DA gain)')
label(ws, 42, 'Total Credit / FV / Derecognition Cost (net)', bold=True)
label(ws, 43, 'as % of Average Loans')

label(ws, 45, 'Add: Share of Net Profit of Associates & Joint Ventures')
label(ws, 46, 'Profit Before Exceptional Items & Tax', bold=True)
label(ws, 48, 'Exceptional Items - gain / (loss)')
label(ws, 49, 'Profit Before Tax (PBT)', bold=True)
label(ws, 50, 'PBT Growth (%, YoY)')
label(ws, 51, 'Memo: Profit Before Tax as reported (audited)')

section(ws, 53, 'Tax')
label(ws, 54, 'Total Tax Expense / (Credit)')
label(ws, 55, 'Effective Tax Rate (%) = Tax / PBT')

label(ws, 57, 'Profit After Tax (PAT = PBT - Tax)', bold=True)
label(ws, 58, 'Less: Non-Controlling Interest')
label(ws, 59, 'PAT attributable to Owners of the Company', bold=True)
label(ws, 60, 'Memo: PAT (total) as reported (audited)')
label(ws, 61, 'PAT (owners) Growth (%, YoY)')

section(ws, 63, 'Memo: Other Comprehensive Income')
label(ws, 64, 'Other Comprehensive Income (net of tax)')
label(ws, 65, 'Total Comprehensive Income', bold=True)

section(ws, 67, 'Dividend')
label(ws, 68, 'Dividend Per Share (Rs, FV Rs 2)')
label(ws, 69, 'Equity Dividend for the Year (Rs Cr, = DPS x period-end shares)')
label(ws, 70, 'Payout Ratio (%, of PAT owners)')

section(ws, 72, 'Per-Share Data (linked from BS)')
label(ws, 73, 'Period-end Shares Outstanding (Cr, FV Rs 2)')
label(ws, 74, 'EPS (Rs) - reported basic (FY24A-26A) / PAT-owners / period-end shares (FY27E+)', bold=True)
label(ws, 75, 'EPS as reported - basic (Rs)')

# ---- historical actuals (Rs Cr, CONSOLIDATED; C=FY24A erstwhile, D=FY25A, E=FY26A merged) ----
hist_ii    = {'C': 5838.63, 'D': 8461.37, 'E': 10623.20}
hist_fc    = {'C': 3687.35, 'D': 5281.88, 'E': 6378.62}
hist_div   = {'C': 0.00,    'D': 57.54,   'E': 52.57}
hist_rent  = {'C': 65.10,   'D': 129.39,  'E': 132.51}
hist_fee   = {'C': 566.99,  'D': 439.50,  'E': 433.95}
hist_svc   = {'C': 0.00,    'D': 15.26,   'E': 11.04}
hist_ooi   = {'C': 232.52,  'D': 1166.50, 'E': 599.22}
hist_oi    = {'C': 66.02,   'D': 342.30,  'E': 179.11}
hist_fce   = {'C': 18.07,   'D': 35.51,   'E': 11.57}
hist_emp   = {'C': 1146.40, 'D': 1621.64, 'E': 1811.24}
hist_dep   = {'C': 152.42,  'D': 213.69,  'E': 902.80}
hist_oe    = {'C': 1038.90, 'D': 1178.92, 'E': 1268.69}
hist_ppop_deck = {'C': 726.12, 'D': 1582.0, 'E': 2294.0}   # deck PPOP (FY25/FY26 from Q4FY26 deck p42)
hist_imp   = {'C': -666.32, 'D': -1581.41, 'E': -321.35}
hist_fvl   = {'C': 262.37,  'D': 410.45,  'E': 1156.30}
hist_drl   = {'C': 3016.19, 'D': 2942.90, 'E': 874.94}
hist_assoc = {'C': -71.83,  'D': 136.61,  'E': 188.93}
hist_exc   = {'C': -1657.68,'D': 0.00,    'E': 1245.36}
hist_pbt_r = {'C': -3615.63,'D': 644.89,  'E': 1383.08}
hist_tax   = {'C': -1640.35,'D': 159.44,  'E': -123.06}
hist_pat_r = {'C': -1975.28,'D': 485.45,  'E': 1506.14}
hist_nci   = {'C': 0.00,    'D': 0.00,    'E': 1.83}
hist_oci   = {'C': 88.96,   'D': 177.83,  'E': -276.66}
hist_dps   = {'C': 0.00,    'D': 9.95,    'E': 11.01}   # total final dividend / period-end shares (225.48/22.66; 249.35/22.66)
hist_eps_r = {'C': -0.92,   'D': 21.55,   'E': 66.49}

for c in HP:
    put(ws, f'{c}5', hist_ii[c]);  put(ws, f'{c}7', hist_fc[c])
    put(ws, f'{c}13', hist_div[c]); put(ws, f'{c}14', hist_rent[c]); put(ws, f'{c}15', hist_fee[c])
    put(ws, f'{c}16', hist_svc[c]); put(ws, f'{c}17', hist_ooi[c]);  put(ws, f'{c}18', hist_oi[c])
    put(ws, f'{c}19', hist_fce[c]); put(ws, f'{c}27', hist_emp[c]);  put(ws, f'{c}28', hist_dep[c])
    put(ws, f'{c}29', hist_oe[c])
    put(ws, f'{c}35', hist_ppop_deck[c], 'formula')
    put(ws, f'{c}39', hist_imp[c]);  put(ws, f'{c}40', hist_fvl[c]);  put(ws, f'{c}41', hist_drl[c])
    put(ws, f'{c}45', hist_assoc[c]); put(ws, f'{c}48', hist_exc[c])
    put(ws, f'{c}51', hist_pbt_r[c], 'formula')
    put(ws, f'{c}54', hist_tax[c])
    put(ws, f'{c}58', hist_nci[c])
    put(ws, f'{c}60', hist_pat_r[c], 'formula')
    put(ws, f'{c}64', hist_oci[c])
    put(ws, f'{c}68', hist_dps[c])
    put(ws, f'{c}75', hist_eps_r[c])

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}20', f'={c}13+{c}14+{c}15+{c}16+{c}17+{c}18-{c}19', 'formula', bold=True)
    put(ws, f'{c}23', f'={c}9+{c}20', 'formula', bold=True)
    put(ws, f'{c}30', f'={c}27+{c}28+{c}29', 'formula', bold=True)
    put(ws, f'{c}32', f'=IFERROR({c}30/{c}23,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'={c}23-{c}30', 'formula', bold=True)
    put(ws, f'{c}42', f'={c}39+{c}40+{c}41', 'formula', bold=True)
    put(ws, f'{c}46', f'={c}34-{c}42+{c}45', 'formula', bold=True)
    put(ws, f'{c}49', f'={c}46+{c}48', 'formula', bold=True)
    put(ws, f'{c}55', f'=IFERROR({c}54/{c}49,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}57', f'={c}49-{c}54', 'formula', bold=True)
    put(ws, f'{c}59', f'={c}57-{c}58', 'formula', bold=True)
    put(ws, f'{c}65', f'={c}57+{c}64', 'formula', bold=True)
    put(ws, f'{c}69', f'={c}68*BS!{c}10', 'formula')
    put(ws, f'{c}70', f'=IFERROR({c}69/{c}59,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}73', f'=+BS!{c}10', 'formula')

for c in ['C','D','E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}43', f"=IFERROR({c}42/AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5),\"n/m\")", 'formula', numfmt=PCTFMT)
    for r in (6, 8, 10, 21, 24, 31, 36, 50, 61):
        src = {6:5, 8:7, 10:9, 21:20, 24:23, 31:30, 36:34, 50:49, 61:59}[r]
        put(ws, f'{c}{r}', f'=IFERROR({c}{src}/{p}{src}-1,"n/m")', 'formula', numfmt=PCTFMT)

# headline EPS: reported basic for history, computed on period-end shares for the forecast
for c in HP:
    put(ws, f'{c}74', f'=+{c}75', 'formula', bold=True)
for c in FCST:
    put(ws, f'{c}74', f'={c}59/{c}73', 'formula', bold=True)

note(ws, 77, 'FY24A (col C) is erstwhile-PFL consolidated - it carries the FY24 exceptional LOSS of Rs (1,657.68) Cr '
             '(regulatory provision on AIF investments) and a Rs (1,975.28) Cr reported loss. It is a NARROWER '
             'perimeter than FY25A/FY26A. FY26A: tax is a NET CREDIT of Rs (123) Cr (fresh DTA recognition on ~Rs '
             '24,600 Cr of assessed carried-forward tax losses); exceptional is a Rs 1,245 Cr GAIN (Piramal Imaging '
             'deferred consideration Rs 1,326 Cr + Shriram Life stake-sale, less Rs 81 Cr merger/tax costs); '
             'depreciation Rs 903 Cr is inflated by ex-PEL intangible/investment-property impairment. "Clean" FY26A '
             'PBT-ex-exceptional is only Rs 138 Cr - the deck\'s "Growth business PBT Rs 1,560 Cr" is the better guide '
             'to underlying earnings power. FY27E-30E: Interest Income (row 5) & Finance Costs (row 7) are driven by '
             'the Segment Profile blended-yield & two-instrument cost-of-funds builds; non-interest lines grow off the '
             'assumptions below; the FV + derecognition losses (rows 40-41) NORMALISE sharply lower as the legacy book '
             'finishes running off; exceptional = 0; ETR rises 15%->24% as the DTA is consumed.')

section(ws, 79, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 80, 'Dividend Income (Rs Cr, absolute)')
label(ws, 81, 'Rental Income Growth (%, YoY)')
label(ws, 82, 'Fees & Commission Income Growth (%, YoY)')
label(ws, 83, 'Other Operating Income (Rs Cr, absolute - normalising DOWN from FY26A)')
label(ws, 84, 'Other Income (Rs Cr, absolute)')
label(ws, 85, 'Fees & Commission Expense (Rs Cr, absolute)')
label(ws, 86, 'Employee Benefits Expense Growth (%, YoY)')
label(ws, 87, 'Depreciation, Amortisation & Impairment (Rs Cr, absolute - normalised)')
label(ws, 88, 'Target Cost to Net Total Income (%) - drives Other Expenses (plug)')
label(ws, 89, 'Credit / FV / Derecognition Cost (%, of Average Loans)')
label(ws, 90, 'Share of Associates & JV (Rs Cr, absolute)')
label(ws, 91, 'Effective Tax Rate (%, of PBT)')
label(ws, 92, 'Non-Controlling Interest (Rs Cr, absolute)')
label(ws, 93, 'Dividend Per Share (Rs)')
asm = {
 80: [50.0, 55.0, 60.0, 65.0],
 81: [0.03, 0.03, 0.03, 0.03],
 82: [0.12, 0.12, 0.12, 0.12],
 83: [400.0, 350.0, 300.0, 300.0],
 84: [150.0, 150.0, 160.0, 170.0],
 85: [15.0, 16.0, 17.0, 18.0],
 86: [0.16, 0.15, 0.14, 0.13],
 87: [350.0, 380.0, 400.0, 420.0],
 88: [0.54, 0.50, 0.48, 0.46],
 89: [0.016, 0.015, 0.014, 0.014],
 90: [195.0, 205.0, 215.0, 225.0],
 91: [0.14, 0.19, 0.23, 0.24],
 92: [5.0, 8.0, 10.0, 12.0],
 93: [11.0, 12.0, 12.0, 13.0],
}
for r, vals in asm.items():
    pf = PCTFMT if r in (81, 82, 86, 88, 89, 91) else NUMFMT
    for c, v in zip(FCST, vals):
        put(ws, f'{c}{r}', v, numfmt=pf)
note(ws, 95, 'Calibrated to the FY27 guidance (AUM +~25%, consol PAT +~50%, RoAUM ~2.5% Q4FY27 exit; RoAUM >3% and '
             'AUM-to-equity 4.5-5.0x by Mar-28) and Piramal\'s FY25A-26A ratio history. Other Operating Income '
             '(write-off recoveries + AIF reversals) normalises DOWN from the elevated Rs 599-1,167 Cr FY25/FY26 base. '
             'Depreciation normalises from the inflated FY26A Rs 903 Cr to ~Rs 350-420 Cr. Cost-to-NTI 58% FY26A -> '
             '46% FY30E (retail operating leverage; "opex-to-AUM continues to decline"). Credit/FV/derecognition cost '
             '1.9%->1.5% of avg loans (FY26A 2.3%, FY25A 3.1% - legacy FV/derecognition losses fade; growth-book '
             'credit cost guided "stable" ~1.5%). Associate/JV income ~Rs 195-225 Cr (Alternatives carry + Pramerica '
             'Life). Exceptional = 0. ETR 15%->24% as the ~Rs 2,100 Cr o/s DTA on tax losses is consumed (statutory '
             '25.17%). DPS Rs 11->13 (~15-20% payout, falling as PAT compounds).')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'CONSOLIDATED BALANCE SHEET (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'CONSOLIDATED. FY25A/FY26A = MERGED entity audited (AR2026 p435). FY24A = erstwhile PFL consolidated as '
            'reported (AR2025 p180, Rs lakhs / 100) - narrower pre-merger perimeter. FY23A shows only the '
            'reconstructed net worth / cash skeleton (erstwhile PFL; AR2024 statements are scanned). Each of FY24A/'
            'FY25A/FY26A ties EXACTLY to reported Total Assets. FY27E-FY30E: Cash & Cash Equivalents (row 28) is the '
            'balancing item - CHECK (row 34) = 0.00 every forecast year. A Rs 4,000 Cr equity raise is modelled in '
            'FY27E (board-approved enabling resolution, Q1FY27). Piramal is a systemically-important NON-deposit-'
            'taking NBFC-ICC Upper Layer (legacy deposits run to nil FY26).')

section(ws, 4, 'Liabilities & Equity')
label(ws, 5, 'Equity Share Capital (FV Rs 2; FY24A erstwhile FV Rs 10)')
label(ws, 6, 'Other Equity (amalgamation/capital reserves, securities premium, retained earnings, OCI)')
label(ws, 7, 'Non-Controlling Interest')
label(ws, 8, 'Net Worth (incl. NCI)', bold=True)
label(ws, 10, 'Period-end Shares Outstanding (Cr, FV Rs 2) - drives BVPS/EPS')
label(ws, 11, 'Debt Securities (NCDs + bonds + CP)')
label(ws, 12, 'Borrowings other than Debt Securities (banks + ECB + securitisation + NHB/FI)')
label(ws, 13, 'Deposits (legacy; run to nil)')
label(ws, 14, 'Subordinated Debt Liabilities')
label(ws, 15, 'Total Borrowings', bold=True)
label(ws, 16, 'Trade Payables')
label(ws, 17, 'Other Financial Liabilities')
label(ws, 18, 'Other Non-Financial Liabilities (provisions + current tax + other non-fin)')
label(ws, 19, 'Total Liabilities & Equity', bold=True)
bs_esc = {'B': 21364.69, 'C': 23364.69, 'D': 45.08, 'E': 45.22}
bs_oe  = {'B': -6560.0,  'C': -8469.99, 'D': 27050.86, 'E': 28103.44}
bs_nci = {'B': 0.0,      'C': 0.0,      'D': 0.0,   'E': 42.81}
bs_ds  = {'C': 28714.66, 'D': 35821.73, 'E': 31591.97}
bs_bo  = {'C': 16388.32, 'D': 29538.98, 'E': 48269.35}
bs_dep = {'C': 450.00,   'D': 88.39,    'E': 0.00}
bs_sub = {'C': 127.23,   'D': 127.51,   'E': 127.89}
bs_tp  = {'C': 356.01,   'D': 415.24,   'E': 427.12}
bs_ofl = {'C': 1259.65,  'D': 1109.55,  'E': 1137.20}
bs_onl = {'C': 3667.60,  'D': 746.07,   'E': 801.47}
for c in HIST:
    put(ws, f'{c}5', bs_esc[c]); put(ws, f'{c}6', bs_oe[c]); put(ws, f'{c}7', bs_nci[c])
for c in HP:
    put(ws, f'{c}11', bs_ds[c]); put(ws, f'{c}12', bs_bo[c]); put(ws, f'{c}13', bs_dep[c])
    put(ws, f'{c}14', bs_sub[c]); put(ws, f'{c}16', bs_tp[c]); put(ws, f'{c}17', bs_ofl[c])
    put(ws, f'{c}18', bs_onl[c])
for c in HIST:
    put(ws, f'{c}8', f'={c}5+{c}6+{c}7', 'formula', bold=True)
    put(ws, f'{c}10', f'={c}5/$B$60', 'formula')
for c in HP:
    put(ws, f'{c}15', f'={c}11+{c}12+{c}13+{c}14', 'formula', bold=True)
    put(ws, f'{c}19', f'={c}8+{c}15+{c}16+{c}17+{c}18', 'formula', bold=True)

section(ws, 21, 'Assets')
label(ws, 22, 'Loans (Net Advances, net of ECL)')
label(ws, 23, 'Investments (treasury + legacy / AIF book + credit substitutes)')
label(ws, 24, 'Investment Property + Asset Held for Sale (ex-PEL non-core; Shriram GI stake)')
label(ws, 25, 'Fixed Assets (PPE + ROU + intangibles + goodwill + intangibles-under-dev)')
label(ws, 26, 'Deferred Tax Assets (net)')
label(ws, 27, 'Other Assets (bank bal. other + receivables + derivatives + other fin + tax + other non-fin)')
label(ws, 28, 'Cash & Cash Equivalents (balancing item)')
label(ws, 29, 'Total Assets', bold=True)
bs_loan = {'C': 48275.91, 'D': 65791.18, 'E': 84838.02}
bs_inv  = {'C': 8307.28,  'D': 12538.67, 'E': 9813.83}
bs_ip   = {'C': 960.38,   'D': 4239.10,  'E': 3203.57}
bs_fa   = {'C': 817.73,   'D': 780.03,   'E': 636.18}
bs_dta  = {'C': 2538.29,  'D': 2740.43,  'E': 2767.39}
bs_oa   = {'C': 3001.52,  'D': 3862.16,  'E': 5164.36}
bs_cash = {'B': 1928.02,  'C': 1957.06,  'D': 4991.84, 'E': 4123.12}
for c in HP:
    put(ws, f'{c}22', bs_loan[c]); put(ws, f'{c}23', bs_inv[c]); put(ws, f'{c}24', bs_ip[c])
    put(ws, f'{c}25', bs_fa[c]);   put(ws, f'{c}26', bs_dta[c]); put(ws, f'{c}27', bs_oa[c])
for c in HIST:
    put(ws, f'{c}28', bs_cash[c])
for c in HP:
    put(ws, f'{c}29', f'=SUM({c}22:{c}28)', 'formula', bold=True)

label(ws, 31, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
label(ws, 32, 'Memo: reported Total Assets (audited) - historical tie')
label(ws, 34, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
rep_ta = {'C': 65858.17, 'D': 94943.41, 'E': 110546.47}
for c in HP:
    put(ws, f'{c}32', rep_ta[c], 'formula')
    put(ws, f'{c}31', f'={c}22+{c}23', 'formula')
    put(ws, f'{c}34', f'={c}29-{c}19', 'check', numfmt=NUMFMT0)
note(ws, 36, 'FY24A/FY25A/FY26A tie to reported consolidated Total Assets to the rupee (Data Extract Section 1). '
             '"Investment Property + AHFS" (row 24) is the ex-PEL non-core block - investment property Rs 1,832 Cr + '
             'Shriram General Insurance 13.33% stake held-for-sale Rs 1,372 Cr (FY26A); management is monetising it '
             '("unlocking value from non-core assets"). "Other Assets" (row 27) FY26A Rs 5,164 Cr is dominated by '
             'bank balances-other Rs 1,445 Cr, derivative MTM Rs 1,192 Cr (fully-hedged ECB), other financial assets '
             'Rs 1,341 Cr and current-tax assets Rs 663 Cr. DTA (row 26) is shown separately - Rs 2,767 Cr FY26A, '
             'still building on carried-forward tax losses. FY27E-30E: Cash & Cash Equivalents is the balancing plug; '
             'CHECK = 0.00 every year.')

section(ws, 38, 'Memo: Market Reference')
label(ws, 39, 'BSE / NSE Scrip')
label(ws, 40, 'FV per share (Rs)')
label(ws, 41, 'Promoter')
label(ws, 42, 'Regulator')
label(ws, 43, 'Credit Rating')
ws['E39'] = 'NSE PIRAMALF / BSE 500302 (re-listed 07-Nov-2025)'; ws['E39'].font = f_input()
ws['E40'] = 'Rs 2'; ws['E40'].font = f_input()
ws['E41'] = 'Ajay Piramal family / Piramal group (~46-47% post-merger)'; ws['E41'].font = f_input()
ws['E42'] = 'Reserve Bank of India - NBFC-Investment & Credit Company (NBFC-ICC), Upper Layer (CoR 04-Apr-2025; HFC CoR surrendered same day)'; ws['E42'].font = f_input()
ws['E43'] = 'CRISIL / ICRA / CARE AA+ (Stable) - upgraded from AA in FY26; A1+ short-term. S&P BB (Stable); Moody\'s Ba3 (Positive)'; ws['E43'].font = f_input()
ws.column_dimensions['E'].width = 24
note(ws, 44, 'The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model '
             'rebuilds). FV Rs 2 (post-merger). ~22.65 Cr shares (weighted) - the erstwhile PFL equity capital held '
             'by PEL was cancelled and 22,54,77,700 new PFL shares issued 1:1 to PEL shareholders. NO split/bonus '
             'since. A Rs 4,000 Cr equity raise (board-approved enabling resolution, Q1FY27) is modelled in FY27E.')

section(ws, 46, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 47, 'Net Advances (Loans) Growth Rate (%, YoY)')
label(ws, 48, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 49, 'Debt Securities as % of Total Borrowings')
label(ws, 50, 'Deposits (Rs Cr, absolute)')
label(ws, 51, 'Subordinated Debt (Rs Cr, absolute)')
label(ws, 52, 'Other Financial Liabilities (% of Loans)')
label(ws, 53, 'Other Non-Financial Liabilities (% of Loans)')
label(ws, 54, 'Trade Payables (% of Loans)')
label(ws, 55, 'Investments (Rs Cr, absolute - legacy book run-off then modest growth)')
label(ws, 56, 'Investment Property + AHFS (Rs Cr, absolute - non-core monetisation)')
label(ws, 57, 'Fixed Assets Growth (%, p.a.)')
label(ws, 58, 'Deferred Tax Assets (Rs Cr, absolute - consumed over time)')
label(ws, 59, 'Other Assets (% of Loans)')
label(ws, 60, 'Face Value (Rs)')
label(ws, 61, 'Equity Capital Raised (Rs Cr)')
label(ws, 62, 'Issue Price per Share (Rs)')
put(ws, 'B60', 2)
loan_g   = [0.25, 0.22, 0.20, 0.18]
bor_mult = [0.98, 1.00, 1.02, 1.04]
ds_pct   = [0.38, 0.36, 0.35, 0.34]
dep_abs  = [0.0, 0.0, 0.0, 0.0]
sub_abs  = [128.0, 128.0, 128.0, 128.0]
ofl_pct  = [0.013, 0.013, 0.013, 0.013]
onl_pct  = [0.010, 0.010, 0.010, 0.010]
tp_pct   = [0.005, 0.005, 0.005, 0.005]
inv_abs  = [9000.0, 9500.0, 10500.0, 12000.0]
ip_abs   = [2400.0, 1800.0, 1500.0, 1500.0]
fa_g     = [0.10, 0.10, 0.08, 0.08]
dta_abs  = [2700.0, 2400.0, 2000.0, 1600.0]
oa_pct   = [0.060, 0.058, 0.056, 0.055]
raise_abs= [4000.0, 0.0, 4000.0, 0.0]
price    = [1270.0, 1.0, 1650.0, 1.0]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}47', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}48', v, numfmt=XRAT)
for c, v in zip(FCST, ds_pct):   put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_abs):  put(ws, f'{c}50', v)
for c, v in zip(FCST, sub_abs):  put(ws, f'{c}51', v)
for c, v in zip(FCST, ofl_pct):  put(ws, f'{c}52', v, numfmt=PCTFMT)
for c, v in zip(FCST, onl_pct):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, tp_pct):   put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_abs):  put(ws, f'{c}55', v)
for c, v in zip(FCST, ip_abs):   put(ws, f'{c}56', v)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}57', v, numfmt=PCTFMT)
for c, v in zip(FCST, dta_abs):  put(ws, f'{c}58', v)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}59', v, numfmt=PCTFMT)
for c, v in zip(FCST, raise_abs):put(ws, f'{c}61', v)
for c, v in zip(FCST, price):    put(ws, f'{c}62', v)
note(ws, 64, 'Net Advances growth 25% FY27E (guidance) -> 22% FY28E (~Rs 1.5 L Cr AUM by Mar-28) -> 20% -> 18%. '
             'Borrowings/Net-Advances multiple 0.98x->1.04x - a gentle re-levering as AUM-to-equity moves 3.6x FY26A '
             'toward the 4.5-5.0x Mar-28 target (borrowings/loans is a proxy; AUM/equity is higher because of off-book '
             'AUM). Debt Securities fall to ~34% of borrowings (FY26A ~40%) - the FY26 mix shift OUT of NCDs INTO '
             'bank + ECB continues. Investments run off toward ~Rs 9,000 Cr then grow modestly (legacy/AIF book '
             'winds down; treasury rebuilds). Investment Property + AHFS monetised toward ~Rs 1,500 Cr. DTA consumed '
             'Rs 2,767 Cr -> Rs 1,600 Cr as tax losses are utilised. TWO equity raises modelled - Rs 4,000 Cr FY27E '
             '(board-approved, ~Rs 1,270/sh) and Rs 4,000 Cr FY29E (~Rs 1,650/sh) - because Piramal\'s ~Rs 28k Cr net '
             'worth earns only ~5-9% ROE, so ~20% RWA growth cannot be funded from retained earnings alone. Cash & '
             'Cash Equivalents is the balancing plug.')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'YIELD & FUNDING PROFILE (Piramal reports ONE Ind AS 108 segment - "lending and investing" within India)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Product & Portfolio Mix (%, investor-deck disclosure, non-GAAP MIS - Q1FY27 PPT p48)')
label(ws, 5, 'Retail - % of Growth AUM')
label(ws, 6, 'Wholesale 2.0 (RE + CMML) - % of Growth AUM')
label(ws, 7, 'Legacy (discontinued wholesale) - % of Total AUM')
label(ws, 8, 'Mortgages (Housing + LAP) - % of Retail AUM')
label(ws, 9, 'Unsecured (PL + UBL + digital + rural micro) - % of Retail AUM')
label(ws, 10, 'Blended Retail AUM Yield (%, deck)')
label(ws, 11, 'Wholesale 2.0 Average Yield (%, deck)')
seg_ret  = [None, None, 0.87, 0.87, 0.87, 0.87, 0.87, 0.87]
seg_ws   = [None, None, 0.13, 0.13, 0.13, 0.13, 0.13, 0.13]
seg_leg  = [0.45, 0.21, 0.09, 0.03, 0.02, 0.015, 0.01, 0.01]
seg_mort = [None, None, None, 0.71, 0.70, 0.70, 0.70, 0.70]
seg_uns  = [None, None, None, 0.25, 0.25, 0.26, 0.26, 0.26]
seg_ry   = [None, None, None, 0.142, 0.141, 0.139, 0.137, 0.135]
seg_wy   = [None, None, None, 0.143, 0.142, 0.141, 0.140, 0.140]
for c, v in zip(ALLC, seg_ret):
    if v is not None: put(ws, f'{c}5', v, numfmt=PCTFMT)
for c, v in zip(ALLC, seg_ws):
    if v is not None: put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, seg_leg): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c, v in zip(ALLC, seg_mort):
    if v is not None: put(ws, f'{c}8', v, numfmt=PCTFMT)
for c, v in zip(ALLC, seg_uns):
    if v is not None: put(ws, f'{c}9', v, numfmt=PCTFMT)
for c, v in zip(ALLC, seg_ry):
    if v is not None: put(ws, f'{c}10', v, numfmt=PCTFMT)
for c, v in zip(ALLC, seg_wy):
    if v is not None: put(ws, f'{c}11', v, numfmt=PCTFMT)
note(ws, 13, 'Piramal discloses NO Ind AS 108 segment P&L - "lending and investing" within India is the sole '
             'reportable segment (AR2026 std note 40). Mix is investor-deck portfolio detail: Growth AUM = Retail '
             '~87% : Wholesale 2.0 ~13% (Mar-26); Legacy is now <3% of TOTAL AUM and running off (66% at Mar-22). '
             'Retail: mortgages (Housing 11.7% yield + LAP/secured-MSME 12.8%) ~70%, unsecured (UBL 18.8%, salaried '
             'PL 16.6%, digital 14.7%, rural micro 20.8%, used-car 15.5%, gold 17.9%) ~25%, other ~5%. Blended retail '
             'AUM yield 14.2%; Wholesale 2.0 ~14.2%. Because there is no segment P&L, the forecast (below) uses a '
             'single blended yield + two-instrument cost-of-funds build - the same method the PNB Housing / India '
             'Shelter / Aadhar / Aavas models use for a single-segment lender.')

section(ws, 15, '2. Yield on Loans Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 16, 'Average Net Advances (Loans) (Rs Cr)')
label(ws, 17, 'Blended Yield on Average Loans (%) - calibrated / input')
label(ws, 18, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 19, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 20, 'Memo: Model / Audited ratio (%)')
yld = [None, 0.1219, 0.1418, 0.1410, 0.1385, 0.1360, 0.1330, 0.1310]
for c, v in zip(ALLC, yld):
    if v is not None: put(ws, f'{c}17', v, numfmt=PCTFMT)
for c in HP + FCST:
    p = prev_col(c)
    if c == 'C':
        put(ws, f'{c}16', f'=AVERAGE({FY24_LOAN},BS!{c}22)', 'formula')
    elif c == 'D':
        put(ws, f'{c}16', f'=AVERAGE({FY24M_LOAN},BS!{c}22)', 'formula')
    else:
        put(ws, f'{c}16', f'=AVERAGE(BS!{p}22,BS!{c}22)', 'formula')
    put(ws, f'{c}18', f'={c}17*{c}16', 'formula', bold=True)
    put(ws, f'{c}19', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}20', f'=IFERROR({c}18/{c}19,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 22, 'Implied yield = Interest Income / average net Loans. FY24A 12.19% (erstwhile-PFL basis, understated - '
             'the ex-PEL treasury/AIF interest is missing); FY25A 14.83% and FY26A 14.16% on the MERGED basis (higher '
             '- merged interest income now includes ex-PEL treasury income). The deck reports a blended RETAIL AUM '
             'yield of 14.2% and wholesale ~14.2%; the statutory number is on the smaller net-Loans (not AUM) base so '
             'it prints a touch higher. FY27E-30E held 14.16% -> 13.10%: mortgage re-tilt + PLR discipline + repo '
             'transmission, partly offset by the higher-yield unsecured / gold mix scaling up. This Model Interest '
             'Income (row 18) DRIVES PL!row5 for FY27E-30E; FY24A-26A PL keeps the audited hardcode.')

section(ws, 24, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 25, 'Debt Securities (NCD + bonds + CP) - period-end (Rs Cr)')
label(ws, 26, 'Borrowings-other (banks + ECB + securitisation + deposits + subordinated) - period-end (Rs Cr)')
label(ws, 27, 'Total Borrowings (check, = BS row 15)', bold=True)
label(ws, 29, 'Cost of Funds - Debt Securities (%)')
label(ws, 30, 'Cost of Funds - Borrowings-other (%, blended bank + ECB + securitisation)')
label(ws, 31, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 33, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 34, 'Interest Expense - Borrowings-other (Rs Cr)')
label(ws, 35, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 36, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 37, 'Memo: Model / Audited ratio (%)')
for c in HP + FCST:
    put(ws, f'{c}25', f'=+BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}26', f'=BS!{c}12+BS!{c}13+BS!{c}14', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}27', f'={c}25+{c}26', 'formula', numfmt=NUMFMT0, bold=True)
cof_ds = [None, 0.0810, 0.0890, 0.0880, 0.0865, 0.0850, 0.0840, 0.0835]
cof_bo = [None, 0.0800, 0.0880, 0.0870, 0.0855, 0.0845, 0.0835, 0.0830]
for c, v in zip(ALLC, cof_ds):
    if v is not None: put(ws, f'{c}29', v, numfmt=PCTFMT)
for c, v in zip(ALLC, cof_bo):
    if v is not None: put(ws, f'{c}30', v, numfmt=PCTFMT)
for c in HP + FCST:
    p = prev_col(c)
    if c == 'C':
        ds_prev, bo_prev, tot_prev = f'{FY24_DS}', f'{FY24_BO}', f'{FY24_BORTOT}'
    elif c == 'D':
        ds_prev, bo_prev, tot_prev = f'{FY24M_DS}', f'{FY24M_BO}', f'{FY24M_BORTOT}'
    else:
        ds_prev, bo_prev, tot_prev = f'{p}25', f'{p}26', f'{p}27'
    put(ws, f'{c}31', f'=IFERROR({c}35/AVERAGE({tot_prev},{c}27),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'={c}29*AVERAGE({ds_prev},{c}25)', 'formula')
    put(ws, f'{c}34', f'={c}30*AVERAGE({bo_prev},{c}26)', 'formula')
    put(ws, f'{c}35', f'={c}33+{c}34', 'formula', bold=True)
    put(ws, f'{c}36', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}37', f'=IFERROR({c}35/{c}36,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 39, 'Piramal discloses a blended "cost of borrowings" (CoB = interest expense / avg interest-bearing '
             'liabilities): 9.13% Q1FY26 -> 8.84% FY26A -> 8.80% Q1FY27 (down ~37 bps in the cycle; incremental down '
             '100 bps yoy; AA+ upgrade a further tailwind). The per-instrument rates here are set so that rate x '
             'AVERAGE(prior,current) balance reproduces the audited Finance Costs line (row 36) to ~100% for FY24A-'
             'FY26A (row 37). FY27E-30E: rates glide ~50-60 bps lower over the horizon as the AA+ upgrade transmits '
             'and NCD share falls. Total (row 35) DRIVES PL!row7 for FY27E-30E; FY24A-26A PL keeps the audited '
             'hardcode.')

section(ws, 41, '4. Company-Disclosed Operating Parameters (%, reference only) [deck / earnings calls]')
label(ws, 42, 'Consolidated NIM (net income margin = lending-book total income / avg total AUM)')
label(ws, 43, 'Growth-business NIM')
label(ws, 44, 'Cost of Borrowings (CoB, company basis, period-end / exit)')
label(ws, 45, 'Cost-to-Income (Company, deck)')
label(ws, 46, 'Growth-business Credit Cost (%, deck)')
label(ws, 47, 'Growth-business RoAUM (%)')
label(ws, 48, 'AUM-to-Equity (x)')
co_nim = {'D': 0.055, 'E': 0.062}
co_gnim= {'D': 0.069, 'E': 0.069}
co_cob = {'D': 0.0920, 'E': 0.0884}
co_cti = {'D': 0.66, 'E': 0.58}
co_ccb = {'D': 0.017, 'E': 0.015}
co_roa = {'D': 0.017, 'E': 0.021}
co_ae  = {'C': 2.6, 'D': 3.0, 'E': 3.6}
for c, v in co_nim.items(): put(ws, f'{c}42', v, numfmt=PCTFMT)
for c, v in co_gnim.items(): put(ws, f'{c}43', v, numfmt=PCTFMT)
for c, v in co_cob.items(): put(ws, f'{c}44', v, numfmt=PCTFMT)
for c, v in co_cti.items(): put(ws, f'{c}45', v, numfmt=PCTFMT)
for c, v in co_ccb.items(): put(ws, f'{c}46', v, numfmt=PCTFMT)
for c, v in co_roa.items(): put(ws, f'{c}47', v, numfmt=PCTFMT)
for c, v in co_ae.items():  put(ws, f'{c}48', v, numfmt=XRAT)
note(ws, 50, 'Source: Q4FY26 / Q1FY27 investor decks + earnings-call summary. Consol NIM 5.5% FY25A -> 6.2% FY26A -> '
             '6.5% Q1FY27 exit (Growth NIM 6.8-6.9%). RoAUM (Growth business) 1.7% FY25A -> 2.1% FY26A -> guidance '
             '~2.5% Q4FY27 exit and >3% long-range. AUM-to-equity 2.6x FY24A -> 3.0x FY25A -> 3.6x FY26A -> target '
             '4.5-5.0x by Mar-28. Cost-to-income (company) ~66% FY25A -> 58% FY26A -> ~55% Q1FY27, trending to the '
             'high-40s. These are on the company\'s AUM / total-income conventions and are NOT the same as this tab\'s '
             'calibrated yield/CoF (Sections 2-3), which are back-solved to reproduce the statutory P&L.')

section(ws, 52, '5. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 53, 'Implied Yield on Loans (%, = PL Interest Income / Avg Net Loans)')
label(ws, 54, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 55, 'Implied Spread (%) = Yield - Cost of Funds')
for c in HP + FCST:
    p = prev_col(c)
    la = f'{FY24_LOAN}' if c == 'C' else (f'{FY24M_LOAN}' if c == 'D' else f'BS!{p}22')
    bo = f'{FY24_BORTOT}' if c == 'C' else (f'{FY24M_BORTOT}' if c == 'D' else f'BS!{p}15')
    put(ws, f'{c}53', f'=IFERROR(PL!{c}5/AVERAGE({la},BS!{c}22),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}54', f'=IFERROR(PL!{c}7/AVERAGE({bo},BS!{c}15),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'={c}53-{c}54', 'formula', numfmt=PCTFMT)

section(ws, 57, '6. Subsidiary / Associate Snapshot (memo - consol perimeter, AR2026 consol note 48)')
label(ws, 58, 'Key entities')
ws['B58'] = ('Subs (100%): Piramal Alternatives Pvt Ltd (AIF manager) + AIF schemes, DHFL Investments Ltd, Piramal '
             'Payment Services, Piramal Fund Management, Piramal Corporate Tower, PFL ESOP Trust; Piramal Alternatives '
             'India Credit Opportunities Fund II 84.31% (NCI 15.69% - the FY26A NCI). JVs (equity method): Pramerica '
             'Life Insurance 50% (carrying Rs 636 Cr FY26A), India Resurgence Fund schemes 50%/25% (the "Alternatives" '
             'associate income); Piramal Structured Credit Opportunities Fund 25%. Assoc held-for-sale: Shriram '
             'General Insurance 13.33% (Rs 1,372 Cr - the BS AHFS line); Shriram Life Insurance 14.83% SOLD FY26 for '
             'Rs 600 Cr (Rs 263 Cr gain, in the FY26A exceptional). Consolidated PAT (Rs 1,506 Cr FY26A) is CLOSE to '
             'merged standalone PAT (Rs 1,540 Cr) - standalone books a Rs 1,417 Cr intra-group dividend the consol '
             'eliminates, offset by consol JV pick-up + minority.')
ws['B58'].font = f_input()
ws.column_dimensions['B'].width = 52
note(ws, 60, 'Consolidated is the modelling basis. The merged standalone is a memo (Executive Summary / Data Extract '
             'Section 8). Every company KPI and all guidance is consolidated.')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}18", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}35", 'formula')
    put(ws, f'{c}13', f'={c}80', 'formula')
    put(ws, f'{c}14', f'={p}14*(1+{c}81)', 'formula')
    put(ws, f'{c}15', f'={p}15*(1+{c}82)', 'formula')
    put(ws, f'{c}16', f'={p}16', 'formula')
    put(ws, f'{c}17', f'={c}83', 'formula')
    put(ws, f'{c}18', f'={c}84', 'formula')
    put(ws, f'{c}19', f'={c}85', 'formula')
    put(ws, f'{c}27', f'={p}27*(1+{c}86)', 'formula')
    put(ws, f'{c}28', f'={c}87', 'formula')
    put(ws, f'{c}29', f'={c}88*{c}23-{c}27-{c}28', 'formula')
    put(ws, f'{c}35', f'={c}34', 'formula')
    put(ws, f'{c}39', f"={c}89*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}40', 0, 'formula')
    put(ws, f'{c}41', 0, 'formula')
    put(ws, f'{c}45', f'={c}90', 'formula')
    put(ws, f'{c}48', 0, 'formula')
    put(ws, f'{c}51', f'={c}49', 'formula')
    put(ws, f'{c}54', f'={c}91*{c}49', 'formula')
    put(ws, f'{c}58', f'={c}92', 'formula')
    put(ws, f'{c}60', f'={c}57', 'formula')
    put(ws, f'{c}64', 0, 'formula')
    put(ws, f'{c}68', f'={c}93', 'formula')
    put(ws, f'{c}75', f'={c}59/{c}73', 'formula')

###############################################################################
# BS forecast formulas
###############################################################################
ws = wb['BS']
for c in FCST:
    p = prev_col(c)
    nom = f'IF({c}62>0,{c}61/{c}62*{c}60,0)'          # nominal share capital added by the raise
    tgt = f'({c}48*{c}22)'                             # total-borrowings target = multiple x loans
    put(ws, f'{c}5', f'={p}5+{nom}', 'formula')
    put(ws, f'{c}6', f'={p}6+PL!{c}59-PL!{c}69+({c}61-{nom})', 'formula')
    put(ws, f'{c}7', f'={p}7+PL!{c}58', 'formula')     # NCI: prior + minority accretion
    put(ws, f'{c}22', f'={p}22*(1+{c}47)', 'formula')
    put(ws, f'{c}11', f'={c}49*{tgt}', 'formula')
    put(ws, f'{c}13', f'={c}50', 'formula')
    put(ws, f'{c}14', f'={c}51', 'formula')
    put(ws, f'{c}12', f'={tgt}-{c}11-{c}13-{c}14', 'formula')
    put(ws, f'{c}16', f'={c}54*{c}22', 'formula')
    put(ws, f'{c}17', f'={c}52*{c}22', 'formula')
    put(ws, f'{c}18', f'={c}53*{c}22', 'formula')
    put(ws, f'{c}23', f'={c}55', 'formula')
    put(ws, f'{c}24', f'={c}56', 'formula')
    put(ws, f'{c}25', f'={p}25*(1+{c}57)', 'formula')
    put(ws, f'{c}26', f'={c}58', 'formula')
    put(ws, f'{c}27', f'={c}59*{c}22', 'formula')
    put(ws, f'{c}8', f'={c}5+{c}6+{c}7', 'formula', bold=True)
    put(ws, f'{c}10', f'={c}5/$B$60', 'formula')
    put(ws, f'{c}15', f'={c}11+{c}12+{c}13+{c}14', 'formula', bold=True)
    put(ws, f'{c}19', f'={c}8+{c}15+{c}16+{c}17+{c}18', 'formula', bold=True)
    put(ws, f'{c}28', f'={c}19-{c}22-{c}23-{c}24-{c}25-{c}26-{c}27', 'formula')
    put(ws, f'{c}29', f'=SUM({c}22:{c}28)', 'formula', bold=True)
    put(ws, f'{c}31', f'={c}22+{c}23', 'formula')
    put(ws, f'{c}34', f'={c}29-{c}19', 'check', numfmt=NUMFMT0)

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & PROVISIONING - CONSOLIDATED (Rs Cr)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Loans, GNPA & NNPA (company-disclosed consolidated basis)')
label(ws, 5, 'Net Advances / Loans (model base = BS Loans)')
label(ws, 6, 'Gross Stage 3 / GNPA (%, of on-book AUM - deck basis)')
label(ws, 7, 'Net Stage 3 / NNPA (%)')
label(ws, 8, 'Gross Stage 3 / GNPA (Rs Cr) = GNPA% x Loans')
label(ws, 9, 'Provision Coverage Ratio, PCR - Stage 3 (%) = Stage-3 ECL / Gross Stage 3')
label(ws, 10, 'Stage-3 ECL Provision (Rs Cr) = PCR x Gross Stage 3')
label(ws, 11, 'Net Stage 3 (Rs Cr) = Gross Stage 3 - Stage-3 ECL Provision')
label(ws, 12, 'Implied NNPA % check = Net Stage 3 / (Loans - Stage-3 ECL)')
for c in HP + FCST:
    put(ws, f'{c}5', f'=+BS!{c}22', 'formula')
    put(ws, f'{c}8', f'={c}6*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}9*{c}8', 'formula')
    put(ws, f'{c}11', f'={c}8-{c}10', 'formula')
    put(ws, f'{c}12', f'=IFERROR({c}11/({c}5-{c}10),"n/a")', 'formula', numfmt=PCTFMT)
gnpa = [None, 0.0310, 0.0280, 0.0230, 0.0220, 0.0210, 0.0200, 0.0190]
pcr  = [None, 0.510, 0.357, 0.296, 0.320, 0.340, 0.360, 0.380]
nnpa = {'C': 0.0170, 'D': 0.0190, 'E': 0.0160}
for c, v in zip(ALLC, gnpa):
    if v is not None: put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, pcr):
    if v is not None: put(ws, f'{c}9', v, numfmt=PCTFMT)
for c, v in nnpa.items(): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}7', f'={c}12', 'formula', numfmt=PCTFMT)
note(ws, 14, 'GNPA / NNPA on the company\'s consolidated deck basis: GNPA 3.1% (FY24A merged), 2.8% (FY25A), 2.3% '
             '(FY26A), 2.4% (Q1FY27); NNPA 1.7% / 1.9% / 1.6% / 1.6%. GNPA on BS net Loans prints a touch higher than '
             'the deck\'s % of on-book AUM. NO RBI asset-classification divergence any year (AR2026 std note 81). '
             'Stage-3 PCR fell 51% (FY24A) -> 35.7% (FY25A) -> 29.6% (FY26A) as the mix shifted to secured mortgage '
             'retail (structurally low ECL, high collateral) and legacy NPAs were written down; Q1FY27 PCR rose to '
             '31.5% on higher ECL-model assumptions / minimum provision floors (RBI bank-circular read-across). '
             'FY27E-30E: GNPA glides 2.2% -> 1.9% (retail 90+ DPD ~0.6-0.8%, stable; legacy drag fades); PCR rebuilt '
             '32% -> 38%. The LEGACY book (Mar-26 Stage 3 ~14.5%) is <3% of AUM and running off - its stress is not '
             'representative of the Growth book (Wholesale 2.0 Stage 2+3 <0.25%).')

section(ws, 16, '2. Credit / FV / Derecognition Cost (cross-reference to PL)')
label(ws, 17, 'Total Credit / FV / Derecognition Cost (%, PL row 42 / Average Loans)')
label(ws, 18, 'of which Growth-business credit cost (deck, %)')
label(ws, 19, 'Total cost (bps)')
for c in HP + FCST:
    put(ws, f'{c}17', f'=+PL!{c}43', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}19', f'={c}17*10000', 'formula', numfmt='#,##0.0')
for c, v in {'D': 0.017, 'E': 0.015}.items():
    put(ws, f'{c}18', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}18', f'={c}17', 'formula', numfmt=PCTFMT)
note(ws, 21, 'PL row 42 bundles impairment + net FV loss + net loss on derecognition (the deck\'s below-PPOP grouping) '
             '- Rs 2,612 Cr FY24A (3.1% of avg loans - legacy-heavy), Rs 1,772 Cr FY25A, Rs 1,710 Cr FY26A (2.3%). '
             'The Growth-business credit cost the company quotes is much lower (~1.5% FY26A). The forecast normalises '
             'the total toward ~1.5% of avg loans as the legacy FV/derecognition losses run off; if legacy takes '
             'longer to clear, FY27E-28E PAT is the swing.')

section(ws, 23, '3. Ind-AS Stage 1/2/3 Detail (Rs Cr; consolidated - AR2026 risk note 54.4 + deck asset-classification)')
label(ws, 24, 'Stage 1 - Gross Carrying (on-book, ex-DA/co-lending)')
label(ws, 25, 'Stage 1 - ECL Provision')
label(ws, 26, 'Stage 2 - Gross Carrying')
label(ws, 27, 'Stage 2 - ECL Provision')
label(ws, 28, 'Stage 3 - Gross Carrying')
label(ws, 29, 'Stage 3 - ECL Provision')
label(ws, 30, 'POCI (DHFL acquired credit-impaired) - Gross')
label(ws, 31, 'Total on-book AUM - Gross')
label(ws, 32, 'Total ECL Provision')
label(ws, 33, 'PCR - Stage 3 (%)')
label(ws, 34, 'Total ECL / on-book AUM (%)')
label(ws, 35, 'GNPA ratio (deck, %)')
label(ws, 36, 'NNPA ratio (deck, %)')
stg_cols = ['D', 'E']   # FY25A FY26A (deck "total assets" table, Mar-25 / Mar-26)
s1g = [69743, 86350]; s1p = [1095, 1069]
s2g = [1637, 1535];   s2p = [250, 190]
s3g = [1951, 1970];   s3p = [697, 583]
poci= [354, 164]
tag = [73685, 90018]; tap = [2042, 1843]
gnp = [0.028, 0.023]; nnp = [0.019, 0.016]
for c, v in zip(stg_cols, s1g): put(ws, f'{c}24', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, s1p): put(ws, f'{c}25', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, s2g): put(ws, f'{c}26', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, s2p): put(ws, f'{c}27', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, s3g): put(ws, f'{c}28', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, s3p): put(ws, f'{c}29', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, poci): put(ws, f'{c}30', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, tag): put(ws, f'{c}31', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, tap): put(ws, f'{c}32', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, gnp): put(ws, f'{c}35', v, numfmt=PCTFMT)
for c, v in zip(stg_cols, nnp): put(ws, f'{c}36', v, numfmt=PCTFMT)
for c in stg_cols:
    put(ws, f'{c}33', f'=IFERROR({c}29/{c}28,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'=IFERROR({c}32/{c}31,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 38, 'Consolidated on-book stage table (deck "asset classification - total assets", excludes DA Rs 9,074 Cr + '
             'co-lending Rs 2,138 Cr at Mar-26). Stage 2 tiny and falling (Rs 1,535 Cr FY26A, ~1.7%). Stage-3 PCR '
             '35.7% -> 29.6%. Total ECL cover 2.8% -> 2.1% of on-book AUM. AR2026 consol risk note 54.4 gives the '
             'gross-carrying ECL-movement reconciliation (S1 63,883 / S2 1,642 / S3 1,466 FY25 close; S1 83,471 / S2 '
             '1,540 / S3 1,729 FY26 close - "investments and loans", small classification differences vs the deck '
             'table). Write-offs Rs 1,260 Cr FY26A (Rs ~2,804 Cr FY25A). Reference detail - the forecast stage build '
             'runs off the GNPA%/PCR rows 6/9 above.')

section(ws, 40, '4. Movement of Gross & Net NPA (Rs Cr; STANDALONE RBI basis - AR2026 std note 91)')
label(ws, 41, 'Gross NPA - opening / additions / reductions / closing')
label(ws, 42, 'Net NPA - opening / additions / reductions / closing')
label(ws, 43, 'NPA provision - opening / additions / write-off & write-back / closing')
label(ws, 44, 'Net NPA / Net Advances (%, standalone)')
ws['D41'] = '1,429.93 / 3,005.91 / (2,482.51) / 1,953.33 (FY25A)'; ws['D41'].font = f_input()
ws['E41'] = '1,953.33 / 2,125.07 / (2,108.52) / 1,969.88 (FY26A)'; ws['E41'].font = f_input()
ws['D42'] = '495.47 / 1,417.20 / (652.63) / 1,260.04'; ws['D42'].font = f_input()
ws['E42'] = '1,260.04 / 1,154.76 / (1,028.23) / 1,386.57'; ws['E42'].font = f_input()
ws['D43'] = '934.45 / 1,588.72 / (1,829.88) / 693.29'; ws['D43'].font = f_input()
ws['E43'] = '693.29 / 970.32 / (1,080.29) / 583.32'; ws['E43'].font = f_input()
put(ws, 'D44', 0.0185, numfmt=PCTFMT); put(ws, 'E44', 0.0160, numfmt=PCTFMT)
ws.column_dimensions['D'].width = 20; ws.column_dimensions['E'].width = 20
note(ws, 46, 'RBI NPA movement is disclosed on the STANDALONE basis (AR2026 std note 91). Gross NPA Rs 1,953.33 Cr '
             'FY25A -> Rs 1,969.88 Cr FY26A (broadly flat in absolute while the book grew ~29% -> GNPA% fell). Net NPA '
             '/ Net Advances 1.85% -> 1.60%. NPA provisions FELL (Rs 693 Cr -> Rs 583 Cr) as legacy NPAs were written '
             'off (write-off/write-back Rs 1,080 Cr FY26A) and secured retail replaced them. NO RBI divergence (std '
             'note 81, all nil). Frauds FY26: 29 cases, Rs 6.20 Cr. 20-largest-borrower concentration fell 8.35% -> '
             '6.09% of advances.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE REGULATORY (RBI NBFC-ICC / Upper Layer) - ABSOLUTES DERIVED (only %s disclosed)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base (derived)')
label(ws, 5, 'Net Worth (Rs Cr, from BS row 8)')
label(ws, 6, 'Regulatory Capital / Net Worth ratio (x) - derived (DTA + investment book + intangibles deducted)')
label(ws, 7, 'Tier I Capital ~ Regulatory Net Worth (Rs Cr) - derived')
label(ws, 8, 'Tier II Capital (Rs Cr) - derived (Tier II % x RWA)')
label(ws, 9, 'Total Capital (Rs Cr)', bold=True)
reg_ratio = {'C': 0.732, 'D': 0.657, 'E': 0.695, 'F': 0.700, 'G': 0.700, 'H': 0.705, 'I': 0.710}
for c in HP + FCST:
    put(ws, f'{c}5', f'=+BS!{c}8', 'formula')
    put(ws, f'{c}6', reg_ratio[c], numfmt=XRAT)
    put(ws, f'{c}7', f'={c}5*{c}6', 'formula')
    put(ws, f'{c}9', f'={c}7+{c}8', 'formula', bold=True)
note(ws, 11, 'CRAR is a STANDALONE regulatory metric (Piramal is an NBFC-ICC / Upper Layer; CoR received 04-Apr-2025, '
             'HFC licence surrendered same day). Piramal discloses ONLY the CRAR / Tier I / Tier II PERCENTAGES '
             '(AR2026 std note 74; AR2025 std note 62.3.2) - never an absolute RWA or Tier-I figure. So this tab '
             'DERIVES the absolutes (India Shelter / Aavas method): Tier I = Net Worth x a "regulatory / net worth" '
             'ratio (~0.66-0.73x) that strips the ~Rs 9,000 Cr of DTA + investment-book + intangible deductions the '
             'company flagged on the Q1FY27 call. RWA is then back-solved from the reported Tier I % (row 18), so the '
             'modelled CRAR reproduces the disclosed CRAR by construction. FY24A is on the erstwhile-PFL standalone '
             '(CRAR 21.64%); FY25A uses the AR2026 RESTATED merged-basis 23.46% (erstwhile-PFL AR2025 disclosed '
             '21.49% for the same year).')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x)')
label(ws, 16, 'Risk Weighted Assets (Rs Cr) - derived = Tier I / (reported Tier I %)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
label(ws, 18, 'Reported Tier I % (audited disclosure) - used to derive RWA')
rep_t1pct = {'C': 0.2104, 'D': 0.2283, 'E': 0.1932}
for c, v in rep_t1pct.items():
    put(ws, f'{c}18', v, numfmt=PCTFMT)
for c in HP + FCST:
    put(ws, f'{c}14', f'=+BS!{c}29', 'formula')
for c in HP:
    put(ws, f'{c}16', f'={c}7/{c}18', 'formula')
for c in HP + FCST:
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.78, 0.80, 0.82, 0.83]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 19, 'Derived RWA: FY24A ~Rs 50,400 Cr / FY25A ~Rs 78,100 Cr / FY26A ~Rs 1,01,400 Cr (= Tier I / reported '
             'Tier I %). Implied RWA / Total Assets ~0.77-0.92x - below 1.0x because the large DTA, investment-'
             'property, held-for-sale and liquid-asset blocks carry low / nil risk weight, while retail mortgage risk '
             'weights are 35-75%. FY27E-30E holds ~0.78-0.83x, drifting up as the balance sheet re-levers and the '
             'low-risk-weight legacy blocks shrink.')

section(ws, 21, '3. Capital Adequacy Ratios')
label(ws, 22, 'Tier I (%)')
label(ws, 23, 'Tier II (%)')
label(ws, 24, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 25, 'RBI Minimum CRAR (%)')
label(ws, 26, 'CRAR - as reported (audited disclosure)')
rep_t2pct = {'C': 0.0060, 'D': 0.0063, 'E': 0.0045}
for c, v in rep_t2pct.items():
    put(ws, f'{c}8', f'={v}*{c}16', 'formula')
t2_fc = [0.0040, 0.0040, 0.0035, 0.0035]
for c, v in zip(FCST, t2_fc):
    put(ws, f'{c}8', f'={v}*{c}16', 'formula')
for c in HP + FCST:
    put(ws, f'{c}22', f'={c}7/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'={c}8/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'={c}22+{c}23', 'formula', numfmt=PCTFMT, bold=True)
    put(ws, f'{c}25', 0.15, 'input', numfmt=PCTFMT)
rep_crar = {'C': 0.2164, 'D': 0.2346, 'E': 0.1977}
for c, v in rep_crar.items():
    put(ws, f'{c}26', v, numfmt=PCTFMT)
note(ws, 27, 'Historical CRAR (21.64% FY24A erstwhile-PFL / 23.46% FY25A merged / 19.77% FY26A merged - row 26) is the '
             'audited disclosure; the modelled roll-forward (row 24) reproduces it by construction. The FY25->FY26 '
             'fall (23.46% -> 19.77%) is ~+30% RWA growth on ~25% AUM growth against thin ~5% net-worth accretion '
             '(large FV/derecognition losses + DTA still building). Q1FY27 CRAR 18.85% vs the 15% RBI minimum and '
             'management\'s ~18% comfort level -> the Board approved an enabling resolution to raise up to Rs 4,000 Cr '
             'of equity. The model injects Rs 4,000 Cr in FY27E AND a further Rs 4,000 Cr in FY29E - CRAR then travels '
             '~21% (FY27E) -> ~18% (FY28E) -> ~18% (FY29E post-raise) -> ~16% (FY30E). Even with both raises CRAR '
             'trends DOWN, because modelled ROE (~5-9%) is far below the ~20% RWA growth rate - a structural feature '
             'of Piramal\'s large, low-returning equity base and the single biggest capital risk in the story. NO '
             'Tier II currently ("shallow market"); model keeps Tier II thin (~0.35-0.40%).')

section(ws, 29, '4. Q1FY27A Reference (quarter ended 30-Jun-2026, consolidated / standalone-regulatory) [Q1FY27 deck / call]')
label(ws, 30, 'CRAR (%, standalone regulatory)')
label(ws, 31, 'Net Worth - consolidated (Rs Cr)')
label(ws, 32, 'AUM-to-Equity (x)')
label(ws, 33, 'Debt / Equity (x)')
label(ws, 34, 'Board-approved equity raise (Rs Cr)')
put(ws, 'B30', 0.1885, numfmt=PCTFMT); put(ws, 'B31', 28906.0, numfmt=NUMFMT0)
put(ws, 'B32', 3.7, numfmt=XRAT); put(ws, 'B33', 2.85, numfmt=XRAT)
put(ws, 'B34', 4000.0, numfmt=NUMFMT0)
note(ws, 35, 'Reference only [Q1FY27 deck p39 / call]. CRAR 18.85% (Jun-26) vs 19.77% Mar-26. Consol net worth ~Rs '
             '28,906 Cr; gross debt Rs 82,345 Cr (D/E 2.85x); total AUM ~Rs 1,07,000 Cr (AUM/E ~3.7x). Board approved '
             'an enabling resolution to raise up to Rs 4,000 Cr equity ("for growth", not an acquisition; to keep reg '
             'CRAR above the ~18% comfort level). ~Rs 9,000 Cr delta between net worth and regulatory capital (DTA + '
             'investment book + BAU).')

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))
def da_prev(c): return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'CONSOLIDATED AUM BUILD (Rs Cr) + FRANCHISE METRICS')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. Total AUM Roll-Forward (consolidated)')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'AUM-vs-BS gap (DA + co-lending + POCI/SR/PTC + gross-up) (Rs Cr)')
label(ws, 7, 'Total AUM (consolidated)', bold=True)
label(ws, 8, 'Average Total AUM (Rs Cr)')
label(ws, 9, 'Total AUM Growth (%, YoY)')
label(ws, 10, 'of which Growth AUM (Retail + Wholesale 2.0) (Rs Cr)')
label(ws, 11, 'of which Legacy AUM (Rs Cr)')
label(ws, 12, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 84838.02)
put(ws, 'B6', 16392.0)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
put(ws, 'B10', 98423.0); put(ws, 'B11', 2807.0)
gap_g = [0.12, 0.10, 0.09, 0.08]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}12', v, numfmt=PCTFMT)
leg_g = [-0.30, -0.30, -0.25, -0.20]
for c, v in zip(DA_FCST, leg_g): put(ws, f'{c}11', f'={da_prev(c)}11*(1+{v})', 'formula', numfmt=NUMFMT0)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}22', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}12)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'={c}7-{c}11', 'formula', numfmt=NUMFMT0)
note(ws, 14, 'B5/B6 (FY26A): On-Book Net Advances Rs 84,838 Cr (BS Loans); the Rs 16,392 Cr "gap" reconciles to the '
             'disclosed consolidated Total AUM of Rs 1,01,230 Cr - it is DA Rs 9,074 Cr + co-lending Rs 2,138 Cr + '
             'DHFL-acquired off-book DA/PTC ~Rs 5,975 Cr + SR/PTC + gross-up, less inter-classification. FY27E-30E: '
             'on-book from the BS build; the gap grows 8-12%/yr; Legacy AUM (Rs 2,807 Cr FY26A) runs off 20-30%/yr. '
             'Total AUM growth lands ~25% FY27E (guidance) tapering to ~18% FY30E - reaching ~Rs 1.5 L Cr around '
             'Mar-28 (the long-range goal). This row 7 feeds the Executive Summary AUM line and the guidance check.')

section(ws, 16, '2. Franchise & Volume Metrics (consolidated, as disclosed)')
label(ws, 17, 'Retail AUM (Rs Cr)')
label(ws, 18, 'Wholesale 2.0 AUM (Rs Cr)')
label(ws, 19, 'Branch Network (nos.)')
label(ws, 20, 'Cities / States')
label(ws, 21, 'Gold-loan branches (nos.)')
label(ws, 22, 'RoAUM - Growth business (%)')
label(ws, 23, 'Total AUM / Branch (Rs Cr)')
retail = [85885, 108000, 132000, 158000, 186000]
wsale  = [12538, 16000, 20000, 24000, 28000]
branch = [701, 800, 900, 975, 1040]
cities = ['568 / 26', '~620 / 26', '~680 / 27', '~720 / 28', '~760 / 28']
goldbr = [22, 200, 320, 400, 460]
roaum  = [0.021, 0.023, 0.027, 0.029, 0.031]
for c, v in zip(DA_ALL, retail): put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, wsale):  put(ws, f'{c}18', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, branch): put(ws, f'{c}19', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, cities):
    ws[f'{c}20'] = v; ws[f'{c}20'].font = f_input()
for c, v in zip(DA_ALL, goldbr): put(ws, f'{c}21', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, roaum):  put(ws, f'{c}22', v, numfmt=PCTFMT)
for c in DA_ALL:
    put(ws, f'{c}23', f'={c}7/{c}19', 'formula', numfmt=NUMFMT)
note(ws, 25, 'FY26A: Retail AUM Rs 85,885 Cr (+33% yoy), Wholesale 2.0 Rs 12,538 Cr (+38% yoy), 701 branches across '
             '568 cities / 26 states, gold-loan network 22 branches (launched FY26). Growth-business RoAUM 2.1% FY26A '
             '(1.7% FY25A). FY27E-30E: Retail +~25% tapering to +18%; Wholesale 2.0 grows broadly in line; branch adds '
             '~+100/yr (retail scale-up + gold-loan network to 200 by Mar-27, then wider); RoAUM builds 2.1% -> ~3.1% '
             '(the >3% long-range goal; FY27 guidance is ~2.5% at the Q4 exit).')

section(ws, 27, '3. Memo: Annual History (Rs Cr) [decks p45 / AR2026 MD&A]')
ws['B28'] = 'FY22'; ws['C28'] = 'FY23'; ws['D28'] = 'FY24'; ws['E28'] = 'FY25'; ws['F28'] = 'FY26'
for cc in ['B28', 'C28', 'D28', 'E28', 'F28']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 29, 'Total AUM (Rs Cr, consol)')
label(ws, 30, 'Growth AUM (Rs Cr)')
label(ws, 31, 'Legacy AUM (Rs Cr)')
label(ws, 32, 'Legacy % of Total AUM')
label(ws, 33, 'Consolidated PAT (Rs Cr)')
for cc, v in zip(['B','C','D','E','F'], [65000, 64562, 69900, 80765, 101230]): put(ws, f'{cc}29', v, numfmt=NUMFMT0)
for cc, v in zip(['B','C','D','E','F'], [21900, 35509, 55328, 73845, 98423]): put(ws, f'{cc}30', v, numfmt=NUMFMT0)
for cc, v in zip(['B','C','D','E','F'], [43175, 29053, 14572, 6920, 2807]): put(ws, f'{cc}31', v, numfmt=NUMFMT0)
for cc, v in zip(['B','C','D','E','F'], [0.66, 0.45, 0.21, 0.09, 0.03]): put(ws, f'{cc}32', v, numfmt=PCTFMT)
for cc, v in zip(['B','C','D','E','F'], [None, None, None, 485, 1506]):
    if v is not None: put(ws, f'{cc}33', v, numfmt=NUMFMT0)
note(ws, 35, 'Growth AUM scaled ~4.5x since Mar-22 (Rs 21,900 -> 98,423 Cr) while Legacy ran off 93% (Rs 43,175 -> '
             '2,807 Cr) - the "portfolio transformation". Total AUM CAGR FY22-FY26 ~12% on the headline but Growth AUM '
             'CAGR ~45%. Consolidated PAT FY25 Rs 485 Cr (merged basis) -> FY26 Rs 1,506 Cr (+210%). FY22-FY24 total-'
             'AUM figures are approximate (deck rebased history to Piramal Enterprises pre-merger). FY23/FY24 consol '
             'PAT not shown - see the FY24A -> FY25A basis-break note.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - PIRAMAL FINANCE (Rs Cr) - consolidated investor-deck pro-forma basis')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q2FY26-Q1FY27 investor decks, "Profit and loss statement - consolidated" pages [Data Extract '
            'Section 2]. The deck P&L is a PRO-FORMA management presentation - "Total income" = Interest income + '
            'non-interest income - interest expense (a NET metric, NOT the audited "Total Income"); impairment + net '
            'FV loss are bundled into one "loan loss provisions & FV loss/(gain)" line; associate income and '
            'exceptionals are shown separately. It will NOT foot to the statutory PL tab. Carried as-disclosed for '
            'trend visibility.')

qd = {
 6:  ('Interest income (incl. DA upfront strip)', [2504, 2702, 2878, 3038, 3179]),
 7:  ('Less: Interest expense', [1494, 1570, 1651, 1676, 1736]),
 8:  ('Net interest income', [1010, 1132, 1227, 1362, 1442]),
 9:  ('Fee & commission', [114, 121, 124, 75, 127]),
 10: ('Dividend', [15, 9, 12, 16, 18]),
 11: ('Others (incl. write-off recoveries / AIF reversal)', [98, 67, 116, 103, 106]),
 12: ('Other income (total)', [227, 196, 252, 194, 251]),
 13: ('Total income (deck basis)', [1237, 1328, 1480, 1556, 1693]),
 14: ('Less: Operating expenses', [812, 813, 821, 862, 889]),
 15: ('Pre-provision operating profit (PPOP)', [425, 515, 659, 694, 804]),
 16: ('Less: Loan-loss provisions & FV loss / (gain)', [202, 248, 370, 1787, 460]),
 17: ('Add: Associate income', [78, 63, 39, 9, 99]),
 18: ('Profit before tax', [301, 330, 328, -1085, 443]),
 19: ('Less: Current & deferred tax', [25, -78, -73, 3, -18]),
 20: ('Add: Exceptional items', [0, -81, 0, 1590, 0]),
 21: ('Reported net profit after tax', [276, 327, 401, 502, 461]),
 23: ('Total AUM (consol, Rs Cr)', [77572, 82323, 86194, 90018, 95369]),
 24: ('Net worth (consol, Rs Cr)', [27174, 27447, 27872, 28191, 28906]),
 25: ('Gross debt (consol, Rs Cr)', [68767, 71609, 75532, 79945, 82345]),
 26: ('GNPA ratio (%)', [0.028, 0.026, 0.026, 0.023, 0.024]),
 27: ('NNPA ratio (%)', [0.020, 0.018, 0.019, 0.016, 0.016]),
 28: ('Stage-3 PCR (%)', [0.293, 0.294, 0.279, 0.296, 0.315]),
 29: ('Consolidated NIM (%, deck)', [0.055, 0.058, 0.061, 0.065, 0.065]),
 30: ('Cost of borrowings (%, exit)', [0.0913, 0.0894, 0.0891, 0.0884, 0.0880]),
 31: ('Capital Adequacy (%, std reg.)', [0.193, 0.207, 0.203, 0.1977, 0.1885]),
 32: ('Growth-business RoAUM (%)', [0.015, 0.016, 0.019, 0.021, 0.019]),
 33: ('EPS - TTM (Rs)', [25.7, 32.9, 38.9, 66.5, 74.6]),
 34: ('Book value per share (Rs)', [1203, 1214, 1233, 1247, 1271]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None:
            continue
        pf = PCTFMT if r in (26, 27, 28, 29, 30, 31, 32) else NUMFMT
        put(ws, f'{c}{r}', v, numfmt=pf)
ws.column_dimensions['A'].width = 52
note(ws, 36, 'The quarterly shape: consol PAT compounded Rs 276 Cr (Q1FY26) -> Rs 461 Cr (Q1FY27), +67% YoY, on +43% '
             'NII growth and a ~57 bps opex-ratio improvement. Q4FY26 is DISTORTED - PBT (1,085) Cr on Rs 1,787 Cr of '
             'legacy/AIF FV write-downs, but Net PAT Rs 502 Cr after Rs 1,590 Cr of exceptionals (Imaging + Shriram) '
             'and a tax credit. Consol NIM 5.5% -> 6.5%; CoB 9.13% -> 8.80%; GNPA 2.8% -> 2.4%; PCR 29.3% -> 31.5% '
             '(Q1FY27 up on higher ECL floors); Growth RoAUM 1.5% -> 1.9% (Q1 seasonally low; guidance ~2.5% Q4FY27 '
             'exit). Q1FY26 interest income carried a +Rs 105 Cr ECL rebalancing benefit; Q1FY27 DA upfront cut to '
             'Rs 85 Cr (from Rs 120 Cr) - a deliberate NIM/other-income trade-off.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'PIRAMAL FINANCE - RATIO ANALYSIS (CONSOLIDATED)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 1300
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab '
            'is in Rs Crore. Percentages, x-ratios and per-share (Rs) values are unaffected. CMP (B3) is a manual '
            'reference price - not in any filing; edit for a live quote. It is preserved across model rebuilds. '
            'FY23A is blank; FY24A is erstwhile-PFL (narrower perimeter); FY25A->FY26A is the first clean comparable '
            'pair (see PL/BS notes).')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Net Total Income', 23), 12: ('Total Operating Expenditure', 30),
         14: ('Credit / FV / Derecognition Cost (net)', 42), 15: ('Profit Before Tax', 49),
         16: ('Tax', 54), 17: ('Profit After Tax (owners)', 59)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income (net)')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}20*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}34*10', 'formula')

section(ws, 19, 'Balance Sheet (Rs Mn)')
set_years(ws, 19, ALLC, YALL)
bsmap = {20: ('Equity Capital', 5), 21: ('Other Equity', 6), 22: ('Net Worth (incl. NCI)', 8),
         23: ('Total Borrowings', 15), 24: ('Other Liabilities', 16),
         25: ('Total Liabilities & Equity', 19),
         26: ('Investments + Inv. Property + AHFS', 23), 27: ('Loans (Net)', 22), 28: ('Fixed Assets + DTA', 25),
         29: ('Other Assets', 27), 30: ('Cash & Cash Equivalents', 28), 31: ('Total Assets', 29)}
for r, (lab, src) in bsmap.items():
    label(ws, r, lab, bold=(r in (22, 25, 31)))
    for c in ALLC:
        if r == 26:
            put(ws, f'{c}{r}', f'=(BS!{c}23+BS!{c}24)*10', 'formula')
        elif r == 28:
            put(ws, f'{c}{r}', f'=(BS!{c}25+BS!{c}26)*10', 'formula')
        elif r == 24:
            put(ws, f'{c}{r}', f'=(BS!{c}16+BS!{c}17+BS!{c}18)*10', 'formula')
        else:
            put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (22, 25, 31)))

section(ws, 33, 'Growth Matrix - P&L (%, YoY)')
set_years(ws, 33, ALLC, YALL)
for r in [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
    label(ws, r + 27, ws[f'A{r}'].value)
    for c in FCST + ['D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 27}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 46, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 46, ALLC, YALL)
for r in [22, 23, 27, 31]:
    put(ws, f'A{r + 25}', ws[f'A{r}'].value); ws[f'A{r + 25}'].font = f_formula()
    for c in FCST + ['D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 25}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 58, 'Asset Quality')
set_years(ws, 58, ALLC, YALL)
label(ws, 59, 'Gross Stage 3 / GNPA (%)')
label(ws, 60, 'Net Stage 3 / NNPA (%)')
label(ws, 61, 'Provision Coverage Ratio, PCR - Stage 3 (%)')
label(ws, 62, 'Stage-3 ECL Provision (Rs Mn)')
label(ws, 63, 'Credit / FV / Derecognition Cost (%, of avg Loans)')
for c in HP + FCST:
    put(ws, f'{c}59', f"=+'Asset Quality'!{c}6", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}60', f"=+'Asset Quality'!{c}7", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}61', f"=+'Asset Quality'!{c}9", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}62', f"=+'Asset Quality'!{c}10*10", 'formula')
    put(ws, f'{c}63', f"=+'Asset Quality'!{c}17", 'formula', numfmt=PCTFMT)

section(ws, 65, 'Yields / Costs / Margins')
set_years(ws, 65, ALLC, YALL)
label(ws, 66, 'Yield on Loans (%, = Interest Income / Avg Net Loans)')
label(ws, 67, 'Cost of Funds (%, = Finance Costs / Avg Total Borrowings)')
label(ws, 68, 'Spread (%) = Yield - Cost of Funds')
label(ws, 69, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 70, 'NTI / Average Total Assets (%)')
for c in HP + FCST:
    p = prev_col(c)
    put(ws, f'{c}66', f"=+'Segment Profile'!{c}53", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Segment Profile'!{c}54", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f'={c}66-{c}67', 'formula', numfmt=PCTFMT)
    if c == 'C':
        put(ws, f'{c}69', f'=IFERROR({c}9/(BS!{c}31*10),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f'=IFERROR({c}11/(BS!{c}29*10),"n/a")', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}69', f'=IFERROR({c}9/(AVERAGE(BS!{p}31,BS!{c}31)*10),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f'=IFERROR({c}11/(AVERAGE(BS!{p}29,BS!{c}29)*10),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 72, 'Other Operating Indicators')
set_years(ws, 72, ALLC, YALL)
label(ws, 73, 'Cost to Net Total Income (%)')
label(ws, 74, 'Interest Income / Total Income (%)')
label(ws, 75, 'Non-Interest Income / Net Total Income (%)')
label(ws, 76, 'Debt-Equity Ratio (x) = Total Borrowings / Net Worth')
label(ws, 77, 'Leverage (x) = Total Assets / Net Worth')
for c in HP + FCST:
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
for c in HP + FCST:
    put(ws, f'{c}80', f"=+'Capital Adequacy'!{c}24", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f"=+'Capital Adequacy'!{c}22", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f"=+'Capital Adequacy'!{c}17", 'formula', numfmt=XRAT)

section(ws, 84, 'Valuation Table')
set_years(ws, 84, ALLC, YALL)
for lab, r in [('Net Profit - owners (Rs Mn)', 85), ('Shares in Issue (Mn, FV Rs 2)', 86), ('EPS (Rs)', 87),
               ('EPS Growth (%)', 88), ('PE (x)', 89), ('Book Value per Share (Rs)', 90), ('P/BV (x)', 91),
               ('Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares', 92), ('P/ABV (x)', 93),
               ('ROAA (%) = PAT / Average Total Assets', 94), ('ROAE (%) = PAT / Average Net Worth', 95),
               ('Dividend Per Share (Rs)', 96), ('Dividend Yield (%)', 97)]:
    label(ws, r, lab)
for c in HP + FCST:
    p = prev_col(c)
    put(ws, f'{c}85', f'={c}17', 'formula')
    put(ws, f'{c}86', f'=+BS!{c}10*10', 'formula')
    put(ws, f'{c}87', f'=+PL!{c}74', 'formula')
    put(ws, f'{c}88', f'=IFERROR({c}87/{p}87-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}89', f'=IF(ISNUMBER($B$3),$B$3/{c}87,"n.m.")', 'formula')
    put(ws, f'{c}90', f'={c}22/{c}86', 'formula')
    put(ws, f'{c}91', f'=IF(ISNUMBER($B$3),$B$3/{c}90,"n.m.")', 'formula')
    put(ws, f'{c}92', f"=({c}22-'Asset Quality'!{c}11*10)/{c}86", 'formula')
    put(ws, f'{c}93', f'=IF(ISNUMBER($B$3),$B$3/{c}92,"n.m.")', 'formula')
    if c == 'C':
        put(ws, f'{c}94', f'={c}17/{c}31', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}95', f'={c}17/{c}22', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}94', f'={c}17/AVERAGE({p}31,{c}31)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}95', f'={c}17/AVERAGE({p}22,{c}22)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}96', f'=+PL!{c}68', 'formula')
    put(ws, f'{c}97', f'=IF(ISNUMBER($B$3),{c}96/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 99, 'CMP (B3) is a manual reference price. EPS ties as-reported (FY24A Rs (0.92) [FV 10]; FY25A Rs 21.55, '
             'FY26A Rs 66.49 [FV 2]). FY26A BVPS ~Rs 1,244 (net worth Rs 28,191 Cr / 22.66 Cr shares). ROAE FY26A '
             '~5.5% on the merged consol net worth (the deck\'s "Consol RoE" ~5-8% - depressed by the ex-PEL non-'
             'earning DTA/investment/AHFS blocks; "Growth RoE" is ~8%). ROAE rises through the forecast as the DTA is '
             'consumed and earnings compound. FY24A/FY25A ROAE/growth cells span the merger basis-change - read with '
             'the PL/BS notes.')

section(ws, 101, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 101, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 102), ('Less: Cost of Funds (Finance Costs)', 103),
               ('Net Interest Margin', 104), ('Add: Non-Interest & Other Income', 105),
               ('Less: Operating Expenses', 106), ('Less: Credit / FV / Derecognition Cost', 107),
               ('Add: Associates / JV + Exceptionals', 108), ('PBT Margin', 109), ('Less: Tax', 110),
               ('ROAA', 111), ('Leverage (x) = Avg Total Assets / Avg Net Worth', 112),
               ('ROAE (%) = ROAA x Leverage', 113)]:
    label(ws, r, lab, bold=(r == 113))
for c in HP + FCST:
    p = prev_col(c)
    base = f'AVERAGE(BS!{p}29,BS!{c}29)*10' if c != 'C' else f'BS!{c}29*10'
    basenw = f'AVERAGE({p}22,{c}22)' if c != 'C' else f'{c}22'
    put(ws, f'{c}102', f'={c}7/({base})', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}103', f'={c}8/({base})', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}104', f'={c}102-{c}103', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}105', f'={c}10/({base})', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}106', f'={c}12/({base})', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}107', f'={c}14/({base})', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}108', f'=(PL!{c}45+PL!{c}48)*10/({base})', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}109', f'={c}104+{c}105-{c}106-{c}107+{c}108', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}110', f'={c}16/({base})', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}111', f'={c}109-{c}110', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}112', f'=({base})/({basenw})', 'formula', numfmt=XRAT)
    put(ws, f'{c}113', f'={c}111*{c}112', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 115, 'All Du Pont lines on AVERAGE TOTAL ASSETS. FY26A ROAA ~1.5% and ROAE ~5.5% (merged consol) are '
              'depressed by the large non-earning ex-PEL blocks (DTA, investment property, AHFS) and the FV/'
              'derecognition losses. The company frames earnings on "Growth business RoAUM" (2.1% FY26A, guided >3%) '
              'and "Growth RoE" (~8%). The forecast lifts ROAA toward ~2.0-2.5% and ROAE toward the low-teens as the '
              'legacy losses fade, the DTA is consumed and operating leverage builds. FY24A (col C) uses closing '
              'balances only.')

section(ws, 117, 'Reference - FY27 Guidance & Long-Range Goals (AR2026 + Q1FY27 call, 16-Jul-2026)')
label(ws, 118, 'AUM Growth')
label(ws, 119, 'Profit Growth')
label(ws, 120, 'Returns')
label(ws, 121, 'Leverage / Capital')
label(ws, 122, 'Asset Quality')
label(ws, 123, 'Strategy')
ref = {
 118: 'FY27 total AUM growth ~25% (Q1FY27 +25% yoy to ~Rs 1,07,000 Cr; Growth AUM +32%, 98% of total). Long-range: '
      '2x AUM in ~3 years -> Rs 1.5 lakh crore by Mar-28 (~25% CAGR). Retail the primary engine; gold-loan network '
      'to 200 branches by Mar-27; 100% branch penetration for personal loans within 2-3 quarters.',
 119: 'FY27 consolidated PAT growth ~50% (FY26 was +210% off a Rs 485 Cr base). Growth-business PBT Rs 1,560 Cr FY26 '
      '(+74% yoy) is the cleaner underlying-earnings guide.',
 120: 'FY27 RoAUM ~2.5% at the Q4FY27 exit (Q1 seasonally low, Q4 high). Long-range RoAUM > 3% (Growth business). '
      'Q1FY27 Growth RoAUM 1.9% (from 1.5% Q1FY26, +57 bps opex improvement). Consol NIM 6.5% Q1FY27 (Growth 6.8%).',
 121: 'AUM-to-equity 3.6x FY26 -> target 4.5-5.0x by Mar-28 ("could be updated higher given the AA+ rating and '
      'improved portfolio risk"). Board approved an enabling resolution to raise up to Rs 4,000 Cr equity ("for '
      'growth"). Reg CRAR 18.85% Q1FY27 vs 15% minimum / ~18% management comfort. No Tier II ("shallow market"). '
      'CoB 8.80% Q1FY27, down ~37 bps in the cycle; AA+ upgrade a further tailwind.',
 122: 'GNPA 2.3% FY26 / 2.4% Q1FY27; NNPA 1.6%; retail 90+ DPD ~0.6-0.8% (stable); Growth-business credit cost ~1.5%; '
      'Wholesale 2.0 Stage 2+3 <0.25%; Legacy <3% of AUM and running off. Watch: IT-sector salaried stress (AI / job '
      'cuts) in secured products in South India; structurally weak small-ticket housing demand; wholesale prepayments.',
 123: 'Retail-led, AI-native, "high-tech high-touch"; Growth : Legacy AUM 97:3, Retail : Wholesale 85:15. Non-core '
      'monetisation (Shriram LI sold Rs 600 Cr FY26; Shriram GI stake held for sale). Ratings upgraded to AA+ '
      '(domestic) / BB (S&P) / Ba3 Positive (Moody\'s). Inaugural US$350mn DFI funding from IFC + ADB.',
}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 52
note(ws, 125, 'The FY27E-30E drivers are calibrated to this guidance plus Piramal\'s FY25A-26A ratio history. Model '
              'FY27E output (see Executive Summary): Total AUM growth ~25%, on-book Loans +25%, blended yield ~14.2%, '
              'CoB ~8.6%, credit/FV/derecog cost ~1.9% of avg loans, Cost/Income ~54%, ROAA ~1.9%, ROAE ~9%, EPS ~Rs '
              '95, CRAR ~19-20% (with the Rs 4,000 Cr raise); by FY30E RoAUM ~3%, ROAE low-teens. KEY JUDGEMENTS: '
              '(1) the FY24A->FY25A merger basis-break; (2) FY23A is a skeleton; (3) FY26A P&L distortions (DTA '
              'credit, exceptional gain, inflated depreciation); (4) the Rs 4,000 Cr raise timing/size is a modelled '
              'assumption (BS rows 61-62); (5) the legacy-book run-off pace and its residual FV/derecognition losses '
              'are the biggest swing on FY27E-28E PAT (PL rows 40-41 set to 0 - a benign assumption).')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'PIRAMAL FINANCE LTD - CONSOLIDATED FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built CONSOLIDATED financial model for Piramal Finance Ltd (NSE: PIRAMALF / BSE: '
            '500302; re-listed 07-Nov-2025 post-merger; Piramal group promoter ~46-47%), mirroring the structure and '
            'methodology of the companion Northern Arc, Manappuram, Muthoot, Bajaj Finance, Cholamandalam, PNB '
            'Housing, L&T Finance, Aditya Birla Capital, M&M Financial, IIFL, India Shelter, Aadhar, Aptus and Aavas '
            'models. Built from the FY2022-FY2026 Annual Reports, the Q2FY26-Q1FY27 investor PPTs and the Q1FY27 '
            'earnings call - all local source PDFs. See PIRAMAL_Financial_Data_Extract.md for full sourcing. '
            'CONSOLIDATED is the modelling basis (deliberate deviation from the house standalone default, as with '
            'Aptus) because every piece of company guidance and every deck KPI is consolidated. Rs Crore (Ratios '
            'tab: Rs Million).')
ws['A3'].font = f_note()

section(ws, 5, '1. THE MERGER - the single most important thing to understand about this model')
ws['B6'] = 'Detail'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 52
mrg = {
 7:  ('What happened', 'Piramal Enterprises Ltd (PEL, erstwhile holding company / "Transferor") amalgamated INTO its '
      'wholly-owned subsidiary Piramal Finance Ltd (ex-Piramal Capital & Housing Finance Ltd, ex-DHFL; legal '
      'survivor / "Transferee"). Appointed date 01-Apr-2024; NCLT sanction 10-Sep-2025; effective 16-Sep-2025; PEL '
      'delisted, merged PFL relisted 07-Nov-2025. Accounting = "reverse acquisition" (PEL is the accounting '
      'acquirer) + pooling-of-interests (common control).'),
 8:  ('Share terms', '1 PFL share (FV Rs 2) per PEL share - 22,54,77,700 new shares issued; the ~Rs 23,365 Cr of PFL '
      'equity held by PEL cancelled. EPS struck on ~22.65 Cr weighted shares for BOTH FY25 and FY26.'),
 9:  ('History columns', 'B FY23A = erstwhile PFL consol, SKELETON only (AR2024 statements are scanned images). '
      'C FY24A = erstwhile PFL consol as originally reported (AR2025, Rs lakhs) - NARROWER perimeter, carries the '
      'FY24 AIF-provision exceptional loss. D FY25A + E FY26A = MERGED consol, audited (AR2026). '
      'THE FY24A -> FY25A JUMP IS A BASIS CHANGE, NOT ORGANIC GROWTH. The analytical spine is FY25A -> FY26A + '
      'the forecast.'),
 10: ('Why consolidated', 'The reverse-acquisition means the surviving entity\'s "standalone" is itself a '
      'continuation of PEL-consolidated. All guidance / KPIs are consolidated. A merged standalone memo (row 33) is '
      'carried for FY25A/FY26A.'),
}
for r, (k, v) in mrg.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 12, '2. Key Strategic Snapshot (FY26A / Q1FY27A)')
guid = {
 13: ('Business', 'RBI NBFC-ICC / Upper Layer (CoR 04-Apr-2025; HFC licence surrendered same day). Retail-led '
      'diversified lender - housing, LAP / secured MSME, used-car, unsecured business, salaried PL, digital / '
      'merchant, rural micro, gold (launched FY26) + "Wholesale 2.0" RE & corporate mid-market + a run-off "Legacy" '
      'book. 701 branches, 568 cities, 26 states. Growth : Legacy AUM 97:3; Retail : Wholesale 85:15.'),
 14: ('AUM', 'Consolidated Total AUM Rs 1,01,230 Cr FY26A (+25% yoy); Growth AUM Rs 98,423 Cr (+33% yoy, 4.5x since '
      'Mar-22); Legacy Rs 2,807 Cr (-59% yoy, down 93% since Mar-22). Q1FY27 ~Rs 1,07,000 Cr (+25% yoy). '
      'Long-range goal: Rs 1.5 lakh crore by Mar-28 (~25% CAGR).'),
 15: ('FY26A profitability', 'Consolidated PAT Rs 1,506 Cr (+210% yoy from Rs 485 Cr); Total Income (deck) Rs 5,601 '
      'Cr (+22%); PPOP (deck) Rs 2,294 Cr (+45%); Consol NIM 6.2% (6.5% Q1FY27 exit); Growth-business RoAUM 2.1% '
      '(1.7% FY25A); Growth-business PBT Rs 1,560 Cr (+74%). NOTE: FY26A PBT is flattered by a Rs 1,245 Cr '
      'exceptional GAIN (Imaging + Shriram) and a Rs (123) Cr tax CREDIT (fresh DTA on Rs ~24,600 Cr of tax losses), '
      'and depressed by Rs 903 Cr depreciation (ex-PEL intangible impairment) - "clean" PBT-ex-exceptional ~Rs 138 Cr.'),
 16: ('Asset quality', 'GNPA 2.3% FY26A (2.8% FY25A); NNPA 1.6%; Stage-3 PCR 29.6% (35.7% FY25A - fell as the mix '
      'went secured-retail; Q1FY27 rebuilt to 31.5%). Retail 90+ DPD ~0.6%; Growth-business credit cost 1.5%; '
      'Wholesale 2.0 Stage 2+3 <0.25%. NO RBI divergence. Legacy book stress (Stage 3 ~14.5%) is <3% of AUM.'),
 17: ('Capital', 'Standalone regulatory CRAR 19.77% Mar-26 (Tier I 19.32%) / 18.85% Q1FY27 vs 15% minimum & '
      '~18% management comfort. Fell from 23.46% FY25A on ~30% RWA growth vs thin net-worth accretion. Board '
      'approved an enabling resolution to raise up to Rs 4,000 Cr equity - the model injects Rs 4,000 Cr in FY27E AND '
      'a further Rs 4,000 Cr in FY29E, because modelled ROE (~5-9%) is far below the ~20% RWA growth rate. Even so '
      'CRAR drifts to ~16% by FY30E - the biggest capital risk. No Tier II. AUM-to-equity 3.6x FY26A -> target '
      '4.5-5.0x by Mar-28.'),
 18: ('Funding', 'Gross debt Rs 79,945 Cr FY26A (D/E 2.8x). CoB 8.84% FY26A / 8.80% Q1FY27, down ~37 bps in the '
      'cycle. FY26 mix shifted OUT of NCDs INTO bank + ECB (inaugural US$350mn DFI funding from IFC + ADB). '
      'Ratings upgraded to AA+ (CRISIL/ICRA/CARE) from AA; S&P BB; Moody\'s Ba3 Positive - a forward CoB tailwind.'),
 19: ('Dividend', 'Final dividend Rs 225.48 Cr FY25A / Rs 249.35 Cr FY26A (~Rs 10-11/sh on the merged base). '
      'Modelled DPS Rs 11 -> Rs 13 (~15-20% payout, falling as PAT compounds).'),
 20: ('Group', 'Consol perimeter: Piramal Alternatives (AIF) + schemes, DHFL Investments, payment services, fund '
      'management, corporate towers. JVs (equity method): Pramerica Life Insurance 50%, India Resurgence Fund '
      'schemes. Assoc held-for-sale: Shriram General Insurance 13.33% (Rs 1,372 Cr). Consol PAT ~= merged '
      'standalone PAT (Rs 1,506 Cr vs Rs 1,540 Cr).'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 22, "3. This Model's Output Summary (live-linked)")
set_years(ws, 23, ALLC, YALL)
outmap = {24: ('Net Total Income (Rs Cr)', 'PL', 23), 25: ('PPOP (Rs Cr)', 'PL', 34),
          26: ('PAT - owners (Rs Cr)', 'PL', 59),
          27: ('Net Worth incl. NCI (Rs Cr)', 'BS', 8), 28: ('Total Assets (Rs Cr)', 'BS', 29),
          29: ('Net Advances / Loans (Rs Cr)', 'BS', 22)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in HP + FCST:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 30, 'Total AUM (Rs Cr, consolidated)')
label(ws, 31, 'ROAE / RoE (%)')
label(ws, 32, 'ROAA / RoA (%, on avg total assets)')
label(ws, 33, 'Growth-business RoAUM (%)')
label(ws, 34, 'GNPA (%)')
label(ws, 35, 'CRAR (%, std regulatory)')
label(ws, 36, 'EPS (Rs)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
put(ws, 'D30', 80765, numfmt=NUMFMT0)
put(ws, 'E30', "='Disbursement-AUM'!B7", 'formula')
for c in FCST:
    put(ws, f'{c}30', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula')
for c in HP + FCST:
    put(ws, f'{c}31', f'=+Ratios!{c}95', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=+Ratios!{c}94', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f"=+'Asset Quality'!{c}6", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}35', f"=+'Capital Adequacy'!{c}24", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'=+Ratios!{c}87', 'formula', bold=True)
for c in ['E'] + FCST:
    put(ws, f'{c}33', f"=+'Disbursement-AUM'!{DA_BACK.get(c,'B')}22", 'formula', numfmt=PCTFMT)

section(ws, 38, '4. Tab Map')
tabmap = {
 39: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table '
      '(enter CMP), Du Pont, FY27 guidance & long-range-goals reference block.'),
 40: ('Segment Profile', 'One Ind AS 108 segment - product / portfolio mix memo, blended-yield build & two-instrument '
      'cost-of-funds build (the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E), company '
      'operating-parameter table, subsidiary / associate snapshot.'),
 41: ('PL', 'Consolidated Ind-AS P&L. FY24A = erstwhile PFL (narrower); FY25A/FY26A = merged audited; FY23A blank. '
      'Below-PPOP "credit / FV / derecognition cost" grouping follows the deck. Memo rows tie to reported subtotals. '
      'FY27E-30E forecast with the FV/derecognition losses normalising to zero.'),
 42: ('BS', 'Consolidated balance sheet with Cash & Cash Equivalents as the balancing item (CHECK = 0.00 every '
      'forecast year). Ties line-for-line to reported Total Assets for FY24A/FY25A/FY26A. Rs 4,000 Cr equity raise '
      'modelled in FY27E (BS rows 61-62).'),
 43: ('Disbursement-AUM', 'Consolidated Total AUM build (on-book Loans + off-book DA/co-lending/POCI gap), '
      'Growth-vs-Legacy split, franchise metrics, FY22-FY26 history. Feeds the ~25%-AUM-growth / Rs 1.5 L Cr-by-Mar-28 '
      'guidance check.'),
 44: ('Quarterly', 'Q1FY26-Q1FY27 consolidated investor-deck PRO-FORMA P&L + AUM / asset-quality / ratio trend. '
      'Deck presentation (net "Total income", bundled provisions) - will NOT foot to the statutory PL tab.'),
 45: ('Asset Quality', 'GNPA / NNPA / PCR build off BS Loans; consolidated Ind-AS Stage 1/2/3 table (FY25A/FY26A); '
      'standalone RBI NPA-movement memo. Credit / FV / derecognition cost cross-referenced to PL.'),
 46: ('Capital Adequacy', 'Standalone regulatory CRAR - Piramal discloses only %s, so Tier I / RWA absolutes are '
      'DERIVED (Tier I = net worth x a ~0.66-0.73x regulatory ratio that strips the ~Rs 9,000 Cr DTA / investment / '
      'intangible deductions; RWA back-solved from reported Tier I %). Model reproduces the reported CRAR by '
      'construction; forecast injects the Rs 4,000 Cr raise in FY27E.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 34

section(ws, 48, '5. Merged STANDALONE memo (AR2026 p257-258, Rs Cr) - CONSOLIDATED is the model basis')
set_years(ws, 49, ['C', 'D', 'E'], ['', 'FY25A', 'FY26A'])
for lab, r, d, e in [('Total Income', 50, 10660.37, 13329.28), ('Interest income', 51, 8646.35, 10706.94),
                     ('Finance costs', 52, 5188.11, 6294.94), ('PBT (after exceptional)', 53, 745.32, 1347.22),
                     ('PAT', 54, 574.07, 1540.02), ('Basic EPS (Rs, FV 2)', 55, 25.48, 67.98),
                     ('Total Assets', 56, 93826.29, 109542.43), ('Loans', 57, 66085.73, 84927.12),
                     ('Net worth', 58, 27050.34, 28435.12), ('CRAR (std reg.)', 59, 0.2346, 0.1977)]:
    label(ws, r, lab)
    put(ws, f'D{r}', d, numfmt=(PCTFMT if r == 59 else NUMFMT))
    put(ws, f'E{r}', e, numfmt=(PCTFMT if r == 59 else NUMFMT))
note(ws, 61, 'Merged standalone PAT (Rs 1,540 Cr FY26A) is CLOSE to consolidated PAT (Rs 1,506 Cr) - standalone books '
             'a Rs 1,417 Cr intra-group dividend the consol eliminates, offset by consol picking up JV profit + '
             'minority. Standalone CRAR = consolidated-regulatory CRAR (CRAR is a standalone metric). The model is '
             'built on CONSOLIDATED because that is the basis of every company KPI and all guidance.')

note(ws, 63, 'Model built from local source PDFs only. FY25A-FY26A are hardcoded audited MERGED consolidated actuals; '
             'FY24A is erstwhile-PFL consolidated as-reported (narrower perimeter); FY23A is a skeleton (AR2024 '
             'statements are scanned images). FY25A/FY26A BS columns tie to reported Total Assets to the rupee; BS '
             'CHECK = 0.00 for all forecast years. Every FY27E-FY30E driver is calibrated to the explicit guidance '
             '(AUM +~25% FY27 -> Rs 1.5 L Cr by Mar-28; consol PAT +~50% FY27; RoAUM ~2.5% Q4FY27 exit and >3% '
             'long-range; AUM-to-equity 4.5-5.0x by Mar-28; Rs 4,000 Cr equity raise) and Piramal\'s FY25A-26A ratio '
             'history. KEY JUDGEMENT FLAGS: (1) the FY24A -> FY25A merger basis-break - do NOT read FY25A "growth" as '
             'organic; (2) FY23A is a skeleton; (3) FY26A P&L is distorted by the DTA tax credit, the Rs 1,245 Cr '
             'exceptional gain and Rs 903 Cr depreciation - the deck\'s "Growth business PBT Rs 1,560 Cr" is the '
             'better underlying guide; (4) the Rs 4,000 Cr raise timing/size is a modelled assumption (BS rows '
             '61-62); (5) the legacy-book run-off pace and its residual FV/derecognition losses (PL rows 40-41, set '
             'to 0 in the forecast) are the biggest swing on FY27E-28E PAT; (6) Capital-adequacy absolutes are '
             'DERIVED (only %s disclosed). Open once in real Excel to confirm a clean recalculation before external '
             'use.')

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
