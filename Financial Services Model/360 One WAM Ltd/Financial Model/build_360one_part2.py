# ---- part 2: Quarterly + Notes + write + save (exec'd by build_360one_model.py) ----
QC = ['B','C','D','E','F','G']
QL = ['Q1FY26','Q2FY26','Q3FY26','Q4FY26','Q1FY27','Q2FY27']
def qrow(r, label, vals=None, f=None, fmt=N0, bold=False, note=None):
    return (r, label, vals, f, fmt, bold, note)
Q = [
 qrow(6,  "Closing ARR AUM",          [287317,295324,317906,311940,342035,353382]),
 qrow(7,  "  Wealth ARR AUM",         [None,None,None,None,None,252627]),
 qrow(8,  "  Asset Management ARR AUM",[None,None,None,None,None,100754]),
 qrow(9,  "Total AUM (company, new basis from Q2FY26)",[663924,671625,711398,674492,776755,899481]),
 qrow(10, "Average ARR AUM",          [260196,290709,302601,315920,330805,None]),
 qrow(11, "ARR net flows",            [20950,11182,14758,8985,10815,None]),
 qrow(12, "Annual recurring revenue (ARR)",[511,554,619,605,614,706], bold=True),
 qrow(13, "  of which carry income",  [56,61,110,87,55,None]),
 qrow(14, "Transaction & brokerage income",[152,209,186,230,208,190]),
 qrow(15, "Revenue from operations",  None, "={c}12+{c}14", bold=True),
 qrow(16, "Other income",             [63,51,20,-55,47,-43], note="Q2FY27 other income negative: fair-value loss on NSE secondary-market holdings (per management)"),
 qrow(17, "Total revenue",            None, "={c}15+{c}16", bold=True),
 qrow(18, "Employee costs",           [255,285,282,301,328,342]),
 qrow(19, "Admin and other costs",    [96,115,117,117,118,120]),
 qrow(20, "Total costs",              None, "={c}18+{c}19", bold=True),
 qrow(21, "Operating PBT",            None, "={c}15-{c}20", bold=True),
 qrow(22, "PBT (after exceptional / other items)",[374,413,427,363,424,391]),
 qrow(23, "PAT (company; incl. OCI and FCTR)",[287,316,331,292,330,302], bold=True),
 qrow(24, "EPS - basic as reported (Rs)",[7.2,7.8,8.1,7.1,8.1,7.4], fmt=N1),
 qrow(25, "Tangible net worth",       [5693,6195,6327,6722,6882,7268]),
 qrow(26, "Return on equity (reported)",[0.149,0.138,0.140,0.123,0.133,None], fmt=P1),
 qrow(27, "Return on tangible equity (reported)",[0.196,0.206,0.210,0.181,0.194,0.169], fmt=P1),
 qrow(29, "ARR retention (ARR rev x4 / avg ARR AUM, annualised)", None, '=IF(ISNUMBER({c}10),{c}12*4/{c}10,"")', fmt=P2),
 qrow(30, "ARR as % of revenue from operations", None, "={c}12/{c}15", fmt=P1),
 qrow(31, "Cost / total revenue", None, "={c}20/{c}17", fmt=P1),
 qrow(32, "Cost / revenue from operations", None, "={c}20/{c}15", fmt=P1),
 qrow(33, "Operating PBT margin (on revenue from ops)", None, "={c}21/{c}15", fmt=P1),
 qrow(34, "PAT / total revenue", None, "={c}23/{c}17", fmt=P1),
 qrow(35, "ARR AUM YoY (needs year-ago column; shown from Q1FY27 vs Q1FY26)", None, None),
]
def write_quarterly():
    ws = wb.create_sheet(QT)
    ws['A1'] = "360 ONE WAM Ltd"; ws['A1'].font = F_TITLE
    ws['A2'] = "Quarterly: management-format results, Q1FY26-Q2FY27 (consolidated, Rs Cr)"; ws['A2'].font = F_NOTE
    ws['A3'] = "Source: investor decks and results (Q2FY27 from result release and call). Blue = reported input, black = formula. n.d. = not disclosed in documents read."; ws['A3'].font = F_NOTE
    ws['A5'] = "Particulars"
    for c, l in zip(QC, QL): ws[c+'5'] = l
    for c in ['A']+QC:
        ws[c+'5'].font = Font(bold=True, color="FFFFFF"); ws[c+'5'].fill = FILL_SEC
        ws[c+'5'].alignment = Alignment(horizontal='left' if c=='A' else 'center')
    ws.column_dimensions['A'].width = 56
    for c in QC: ws.column_dimensions[c].width = 12
    ws.column_dimensions['I'].width = 60
    ws.freeze_panes = 'B6'
    for r, label, vals, f, fmt, bold, note in Q:
        if r == 35: continue
        ws['A%d'%r] = label
        if bold: ws['A%d'%r].font = F_BOLD
        for i, c in enumerate(QC):
            if vals is not None:
                v = vals[i]
                if v is None:
                    ws['%s%d'%(c,r)] = "n.d."; ws['%s%d'%(c,r)].alignment = Alignment(horizontal='right'); ws['%s%d'%(c,r)].font = F_NOTE
                    continue
                cl = ws['%s%d'%(c,r)]; cl.value = v; cl.font = Font(bold=bold, color=BLUE)
            else:
                cl = ws['%s%d'%(c,r)]; cl.value = f.format(c=c); cl.font = Font(bold=bold)
            cl.number_format = fmt
        if note: ws['I%d'%r] = note; ws['I%d'%r].font = F_NOTE
    ws['A28'] = "Ratios (computed)"; 
    for c in ['A']+QC: ws[c+'28'].fill = FILL_SUB; ws[c+'28'].font = F_BOLD
    ws['A35'] = "ARR AUM growth YoY: Q1FY27 vs Q1FY26"; ws['F35'] = "=F6/B6-1"; ws['F35'].number_format = P1
    ws['A36'] = "PAT growth YoY: Q1FY27 vs Q1FY26"; ws['F36'] = "=F23/B23-1"; ws['F36'].number_format = P1
    ws['A37'] = "ARR AUM growth YoY: Q2FY27 vs Q2FY26"; ws['G37'] = "=G6/C6-1"; ws['G37'].number_format = P1
    ws['A38'] = "PAT growth YoY: Q2FY27 vs Q2FY26"; ws['G38'] = "=G23/C23-1"; ws['G38'].number_format = P1
    ws['A40'] = "H1FY27 (Q1+Q2) PAT"; ws['G40'] = "=F23+G23"; ws['G40'].number_format = N0
    ws['A41'] = "H1FY27 PAT as % of FY27E PAT (P&L tab)"; ws['G41'] = "=G40/'P&L'!G%d" % R(PL, 'pat'); ws['G41'].number_format = P1
    ws['A42'] = "H1FY27 total revenue (Q1+Q2)"; ws['G42'] = "=F17+G17"; ws['G42'].number_format = N0
    ws['A43'] = "H1FY27 operating PBT (Q1+Q2)"; ws['G43'] = "=F21+G21"; ws['G43'].number_format = N0
    ws['A44'] = "H1FY27 operating PBT as % of FY27E operating PBT"; ws['G44'] = "=G43/'P&L'!G%d" % R(PL, 'oppbt'); ws['G44'].number_format = P1
    ws['A45'] = "Q2FY27 notes: PAT shown is the company's headline (incl. OCI/FCTR) - Q2 profit for the period was Rs 300.1 Cr (EPS Rs 7.37 basic). Q2FY26 PAT 316 headline vs Rs 315.5 Cr statutory."
    ws['A45'].font = F_NOTE
    return ws

NOTES = [
 "360 ONE WAM Ltd - model notes",
 "",
 "STRUCTURE",
 "Tabs: Assumptions (all forecast inputs) -> Revenue Model (AUM x retention build) -> P&L (management format; statutory history below) -> Balance Sheet -> Cash Flow -> Ratios; Quarterly holds Q1FY26-Q2FY27.",
 "This is NOT the lender (NIM / credit-cost) pattern: 360 ONE is a fee business. Revenue = ARR (annual recurring revenue: average ARR AUM x retention) + transaction & brokerage. Lending book (loan against shares) is carried in Wealth ARR with its net yield as 'retention'.",
 "",
 "BASIS",
 "Consolidated throughout. Management P&L reports total revenue net of finance costs, fee expense, D&A and impairment; costs = employee + admin only. Statutory P&L is reproduced in the P&L tab (history) and reconciled to the management PBT (bridge row; FY25 has a Rs 87.6 Cr exceptional item).",
 "Company headline PAT (FY26 Rs 1,225 Cr) includes OCI and FCTR; the model's PAT is profit after tax excluding OCI (FY26 Rs 1,216 Cr).",
 "FY25 is the restated figure in AR2026 (net gain on FV 501.5 vs 425.9 earlier; other income 313.8 vs 389.3). FY22 comes from AR2023 comparatives because the FY22 annual-report PDF in the folder is corrupt. FY21 balance sheet unavailable - model starts FY22.",
 "Asset Management AUM: company redefined total AUM from Q2FY26 to include managed/syndicated assets. ARR AUM is unaffected; this model forecasts ARR AUM only and carries history on the old total-AUM basis (memo).",
 "",
 "FORECAST LOGIC (FY27E-FY30E)",
 "ARR AUM: segment growth rates in Assumptions anchored to H1FY27 actuals (Plus +17.9%, Distribution +14.2%, Lending +15.5% vs FY26 close). Retention: Plus ~27 bps, Distribution 65-68 bps (guided 60-70), Lending net yield ~5%, AM ~80 bps incl. carry.",
 "TBR retention set so TBR runs near the guided Rs 175-200 Cr a quarter (includes B&K Securities from FY26).",
 "Costs: segment cost ratios (Wealth ~54% falling to ~52%, AM ~45% to 43%) - consistent with management's 1-1.5% a year cost-to-income improvement inside a 100-200 bps band.",
 "Other income = % of opening investments; FY27E low because H1FY27 other income was only Rs 3 Cr (Q2 negative on NSE fair-value loss).",
 "Dividend: payout % of PAT (FY27 declared so far Rs 6.0 + Rs 7.5 = Rs 13.5 a share, = c.43% of FY27E PAT; forecast payout 48% leaves room for a final dividend).",
 "Equity: UBS warrants (2.05 Cr @ Rs 1,030; maturity 20-Jan-27) and Murarka warrants (0.33 Cr @ Rs 1,174.76) - 75% balance (approx Rs 1,878 Cr incl. both) modelled as received in FY27E with ~2.5 Cr new shares plus ESOP.",
 "Balance sheet: borrowings (debt securities + other) are the plug; all other lines driven by % of revenue, growth or run-rate assumptions. Cash flow is built from balance-sheet movements and ties to BS cash (check row).",
 "",
 "OPEN POINTS / WATCH",
 "1) CMP is not populated - enter it in Assumptions!B7 to light up P/E, P/BV, P/TBV, yield and market-cap rows.",
 "2) Cash-flow history pins reported totals; 'other adjustments' and 'working-capital changes' are balancing lines.",
 "3) Retention and cost drivers are analyst judgement, not guidance, except where marked; B&K / ET Money integration cost not separately modelled.",
 "4) Tangible RoE targeted back toward ~25% by management; model shows the dilution from warrant money first - compare the Ratios tab.",
 "5) Q2FY27 PPT is image-only; Q2FY27 quarterly figures taken from the result release, call and result PDF (OCR). Q2FY27 average ARR AUM, flows and carry shown n.d.",
]
def write_notes():
    ws = wb.create_sheet(NT)
    ws.column_dimensions['A'].width = 160
    for i, t in enumerate(NOTES, 1):
        ws['A%d'%i] = t
        ws['A%d'%i].alignment = Alignment(wrap_text=True, vertical='top')
        if i == 1: ws['A1'].font = F_TITLE
        elif t.isupper(): ws['A%d'%i].font = F_BOLD

# preserve CMP typed by user, if the file already exists
old_cmp = None
if os.path.exists(OUT):
    try:
        w0 = openpyxl.load_workbook(OUT)
        old_cmp = w0[A]['B%d' % R(A, 'cmp')].value
    except Exception as e:
        print("could not read existing file for CMP:", e)

for sh in (A, RM, PL, BS, CF, RT):
    write_sheet(sh)
write_quarterly()
write_notes()
if old_cmp not in (None, ''):
    wb[A]['B%d' % R(A, 'cmp')] = old_cmp
    wb[A]['B%d' % R(A, 'cmp')].font = Font(color=BLUE)
order = [A, RM, PL, BS, CF, RT, QT, NT]
wb._sheets = [wb[n] for n in order]
wb.save(OUT)
print("saved", OUT)
