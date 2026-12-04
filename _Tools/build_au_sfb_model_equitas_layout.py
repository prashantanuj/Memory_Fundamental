"""Rebuild the AU SFB model in the layout of the Equitas SFB model (Excel COM copy of the template).
Rs Mn, standalone. Annual cols B..M = FY17..FY28E (AU data from FY20 = col E)."""
import re, sys, time, shutil
import win32com.client as win32
import openpyxl

TPL = r"D:\AI Work\Banks Model\Small Finance Bank Model\Equitas Small Finance Bank - Model.xlsm"
OLD = r"D:\AI Work\Banks Model\Private Banks Model\_backup\AU Small Finance Bank - Model (first build 04Dec2026).xlsx"
OUT = sys.argv[1]

AN = list('EFGHIJKLM')            # FY20..FY28E
H = list('EFGHIJK')               # actuals FY20..FY26
FC = ['L', 'M']
QC = list('OPQRSTUVWX')           # Q1FY25..Q2FY27
YC = list('JKLMN')                # Q4FY20..Q4FY24 year-end points on Qtrly
NAME = 'AU Small Finance Bank'

old = openpyxl.load_workbook(OLD, data_only=True)
def oldrows(sheet):
    ws = old[sheet]; d = {}
    for r in ws.iter_rows(min_row=4):
        if r[0].value: d.setdefault(str(r[0].value).strip(), [c.value for c in r[1:10]])
    return d
O_PL, O_BS, O_AQ, O_CO = oldrows('PL'), oldrows('BS'), oldrows('Asset Quality'), oldrows('Capital & Ops')

def th(v):  # Rs '000 -> Rs Mn
    return [None if x is None else x / 1000 for x in v]
def cr(v):  # Rs crore -> Rs Mn
    return [None if x is None else x * 10 for x in v]
def vec(s):
    return [None if x == '-' else float(x) for x in s.split()]

# ------------------------------------------------------------------ Excel
xl = win32.DispatchEx('Excel.Application')
xl.Visible = False; xl.DisplayAlerts = False; xl.AskToUpdateLinks = False
xl.AutomationSecurity = 3; xl.ScreenUpdating = False; xl.EnableEvents = False
try:
    wb = xl.Workbooks.Open(TPL, UpdateLinks=0, ReadOnly=True)
    xl.Calculation = -4135
    S = {ws.Name: ws for ws in wb.Worksheets}
    RA, GM, PL, BS, Q, QCH = (S[k] for k in ['Ratios', 'Q2FY27 Guidance Map', 'PL', 'BS', 'Qtrly', 'Quarterly Charts '])
    AQ, ADV, AVG, BOR, SUB, RC, YL = (S[k] for k in ['Asset Quality', 'Adv Analysis', 'Avg BS', 'Borrowings', 'Subordinated Debt', 'Resource Costs', 'Yields'])
    CAP, OPS, CHT, VAL, STORY, DEP, SLIP, SEG, SH1, FUND = (S[k] for k in ['Capital Analysis', 'Operational', 'Chart', 'Valuation', 'Story in Chart', 'Deposits', 'Yearly Gross, Net Slippages %', 'Segment wise Charts', 'Sheet1', 'Fund Valuation Sheet'])
    for ws in wb.Worksheets:
        try: ws.Cells.ClearComments()
        except Exception: pass

    def put(ws, row, cols, vals):
        for c, v in zip(cols, vals):
            if v is None: ws.Range(f'{c}{row}').ClearContents()
            else: ws.Range(f'{c}{row}').Formula = v
    def hist(ws, row, vals): put(ws, row, H, vals)
    def fore(ws, row, f27, f28=None):
        """f may use {c} current col and {p} previous col."""
        for c, p, f in (('L', 'K', f27), ('M', 'L', f27 if f28 is None else f28)):
            ws.Range(f'{c}{row}').Formula = f.format(c=c, p=p) if isinstance(f, str) else f
    def clear(ws, a): ws.Range(a).ClearContents()
    def label(ws, a, t): ws.Range(a).Value = t

    def grab(ws, rows, col):
        return {r: (ws.Range(f'{col}{r}').FormulaR1C1 if ws.Range(f'{col}{r}').HasFormula else None) for r in rows}
    def is_pure(ws, a):
        c = ws.Range(a)
        if not c.HasFormula: return False
        f = c.Formula
        if '#REF' in f or not re.search(r'[A-Z]+\$?\d+', f): return False
        g = re.sub(r"'[^']*'!", '', f)
        g = re.sub(r'\$?[A-Z]+\$?\d+', '', g)
        return not re.search(r'\d+\.\d|\d{4,}', g)

    def annual(ws, first, last, src='K', cols=AN, clear_cols=('B', 'M')):
        """Wipe numbers/formulas in B..M, keeping the template formula pattern of column `src` across `cols`."""
        pat = {r: ws.Range(f'{src}{r}').FormulaR1C1 for r in range(first, last + 1) if is_pure(ws, f'{src}{r}')}
        ws.Range(f'{clear_cols[0]}{first}:{clear_cols[1]}{last}').ClearContents()
        for r, f in pat.items():
            for c in cols: ws.Range(f'{c}{r}').FormulaR1C1 = f
        return pat

    for ws in wb.Worksheets:
        if ws.Range('A2').Value and 'Equitas' in str(ws.Range('A2').Value): ws.Range('A2').Value = NAME
    RA.Range('A2').Value = NAME

    # ============================================================== PL
    annual(PL, 5, 112)
    ceb = O_PL['Commission, exchange & brokerage'][:7]; treas = O_PL['Profit on sale / revaluation of investments'][:7]
    forex = O_PL['Exchange & derivative profit'][:7]; fas = O_PL['Profit on sale of fixed assets'][:7]
    misc = O_PL['Miscellaneous income (incl. PSLC, recoveries)'][:7]
    hist(PL, 7, O_PL['Interest on advances'][:7]); hist(PL, 9, O_PL['Income on investments'][:7])
    hist(PL, 12, O_PL['Interest on RBI / inter-bank balances'][:7]); hist(PL, 15, O_PL['Other interest income'][:7])
    hist(PL, 19, O_PL['Interest on deposits'][:7]); hist(PL, 22, O_PL['Interest on RBI / inter-bank borrowings'][:7])
    hist(PL, 24, O_PL['Other interest (refinance, Tier II, others)'][:7])
    hist(PL, 31, ceb); hist(PL, 34, forex); hist(PL, 36, treas); hist(PL, 38, fas); hist(PL, 39, misc)
    for c in H:
        PL.Range(f'{c}29').Formula = f'={c}31+{c}34+{c}36+{c}38+{c}39'
        PL.Range(f'{c}5').Formula = f'={c}7+{c}9+{c}12+{c}15'
        PL.Range(f'{c}17').Formula = f'={c}19+{c}22+{c}24'
    label(PL, 'A12', 'Interest on RBI balances & inter-bank funds'); label(PL, 'A25', 'as a % of avg borrowings & Sub debt')
    # opex schedule (Rs '000): rent, printing, advt, depn, directors, audit, law, postage, repairs, insurance, DMA, travel, other
    staff = th([7596184, 9801731, 13789217, 17930283, 21036806, 31477604, 38481619])
    opex = th([14178585, 16584252, 24127743, 34402699, 44648036, 59572153, 70018615])
    detail = {55: [988022, 989303, 1376167, 1873180, 2049384, 3038465, 3386876],
              56: [119237, 104157, 221302, 425700, 538410, 583337, 577531],
              57: [241075, 237760, 789469, 1747204, 3338380, 2422417, 2407237],
              58: [886177, 1043685, 1401666, 1854177, 2254439, 2585137, 2715072],
              59: [13726, 18151, 26697, 34079, 30902, 33583, 40254],
              60: [17186, 14082, 20079, 19118, 26861, 35687, 34201],
              61: [221261, 226204, 333901, 689239, 806836, 985809, 932068],
              62: [288609, 381873, 642942, 836366, 994653, 1075094, 992778],
              63: [810838, 923072, 1253464, 1689220, 2326644, 3219991, 3760186],
              64: [199549, 321718, 451783, 669103, 880284, 1275050, 1553978],
              65: [x + y + z for x, y, z in zip([1020083, 927848, 1308202, 2862813, 3834976, 5058670, 5963475],
                                                [429832, 326035, 566832, 986959, 953311, 1194968, 1655583],
                                                [1346806, 1268633, 1946022, 2785258, 5576150, 6586341, 7517757])]}
    for r, v in detail.items():
        hist(PL, r, th(v))
        for c in H: PL.Range(f'{c}{r}').NumberFormat = '#,##0'
    label(PL, 'A65', 'Other expenditure (incl. direct marketing & travel)')
    PL.Rows('54:65').Hidden = False
    hist(PL, 44, opex); hist(PL, 48, staff)
    for c in H:
        PL.Range(f'{c}51').Formula = f'={c}44-{c}48'
        PL.Range(f'{c}50').Formula = f'={c}48/Operational!{c}12'
        PL.Range(f'{c}53').Formula = f'={c}51/Operational!{c}6'
    label(PL, 'A50', 'Per employee (Rs mn)'); label(PL, 'A53', 'Per touchpoint (Rs mn)')
    label(PL, 'A54', 'Other expenses: growth ex-depreciation (forecast input)')
    hist(PL, 71, O_PL['Provisions & contingencies (ex-tax)'][:7])
    for c in H:
        PL.Range(f'{c}86').Formula = f'=Ratios!{c}16*0+{O_PL["Tax"][H.index(c)]}'
        PL.Range(f'{c}86').Value = O_PL['Tax'][H.index(c)]
        PL.Range(f'{c}71').Value = O_PL['Provisions & contingencies (ex-tax)'][H.index(c)]
        PL.Range(f'{c}74').Formula = f"={c}71/'Avg BS'!{c}31"
        PL.Range(f'{c}67').Formula = f'={c}42-{c}44'; PL.Range(f'{c}85').Formula = f'={c}67-{c}71'
        PL.Range(f'{c}90').Formula = f'={c}86/{c}85'
        PL.Range(f'{c}91').Formula = f'={c}85-{c}86'; PL.Range(f'{c}93').Formula = f'={c}91+{c}92'
    label(PL, 'A73', 'Provision for advances');
    eps = [11.39, 19.10, 18.03, 21.86, 22.98, 28.32, 35.40]
    hist(PL, 99, eps)
    hist(PL, 104, [0, 0, 0.5, 1, 1, 1, 1])
    for c in AN:
        PL.Range(f'{c}100').Formula = f'=Ratios!{c}118'
        PL.Range(f'{c}103').Formula = f'={c}104*{c}100'
        PL.Range(f'{c}105').Value = 0
        PL.Range(f'{c}106').Value = 0
        PL.Range(f'{c}107').Formula = f'={c}104/BS!{c}8'
        PL.Range(f'{c}108').Formula = f'={c}103/{c}93'
        PL.Range(f'{c}96').Formula = f'=+Ratios!{c}140'; PL.Range(f'{c}97').Formula = f'=+Ratios!{c}142'
    PL.Range('E110').Formula = '=E93'
    for p, c in zip(AN, AN[1:]): PL.Range(f'{c}110').Formula = f'={c}93-{p}103'
    label(PL, 'A103', 'Equity Dividend (Rs mn)'); label(PL, 'A105', 'Dividend tax (Rs mn)')
    label(PL, 'A110', 'Added to reserves (PAT less previous year dividend, paid this year)')
    # ---- forecast
    fore(PL, 5, '={c}7+{c}9+{c}12+{c}15')
    fore(PL, 7, "=Yields!{c}7*'Avg BS'!{c}31")
    fore(PL, 9, "=Yields!{c}8*'Avg BS'!{c}25")
    fore(PL, 12, "={c}13*'Avg BS'!{c}7"); fore(PL, 13, 0.0007)
    fore(PL, 15, "={c}16*'Avg BS'!{c}7"); fore(PL, 16, 0.0012)
    label(PL, 'A13', 'as a % of avg deposits'); label(PL, 'A16', 'as a % of avg deposits')
    for c in H:
        PL.Range(f'{c}13').Formula = f"={c}12/'Avg BS'!{c}7"; PL.Range(f'{c}16').Formula = f"={c}15/'Avg BS'!{c}7"
        PL.Range(f'{c}23').Formula = f"={c}22/'Avg BS'!{c}9"; PL.Range(f'{c}25').Formula = f"={c}24/'Avg BS'!{c}9"
        PL.Range(f'{c}33').Formula = f"={c}31/'Avg BS'!{c}31"; PL.Range(f'{c}37').Formula = f"={c}36/'Avg BS'!{c}25"
        PL.Range(f'{c}40').Formula = f"={c}39/'Avg BS'!{c}38"
        PL.Range(f'{c}21').Formula = f"={c}19/'Avg BS'!{c}7"
        PL.Range(f'{c}26').Formula = f"=({c}22+{c}24)/('Avg BS'!{c}9+'Avg BS'!{c}14)"
    label(PL, 'A23', 'as a % of avg borrowings');
    fore(PL, 17, '={c}19+{c}22+{c}24')
    fore(PL, 19, "=Yields!{c}11*'Avg BS'!{c}7")
    fore(PL, 22, "={c}23*'Avg BS'!{c}9", "={c}23*'Avg BS'!{c}9"); fore(PL, 23, 0.0755 * 0.05, 0.0765 * 0.05)
    fore(PL, 24, "={c}25*'Avg BS'!{c}9"); fore(PL, 25, 0.0755 * 0.95, 0.0765 * 0.95)
    fore(PL, 29, '={c}31+{c}34+{c}36+{c}38+{c}39')
    fore(PL, 31, '={p}31*(1+{c}32)'); fore(PL, 32, 0.20, 0.19)
    fore(PL, 34, '={p}34*(1+{c}35)'); fore(PL, 35, 0.35, 0.25); label(PL, 'A35', 'yoy growth (forecast input)')
    for p, c in zip(H[4:], H[5:]): PL.Range(f'{c}35').Formula = f'={c}34/{p}34-1'
    for p, c in zip(AN, AN[1:7]): PL.Range(f'{c}32').Formula = f'={c}31/{p}31-1'
    fore(PL, 33, "={c}31/'Avg BS'!{c}31")
    fore(PL, 36, 700, 1000); fore(PL, 37, "={c}36/'Avg BS'!{c}25")
    fore(PL, 38, -50); fore(PL, 39, 700, 800); fore(PL, 40, "={c}39/'Avg BS'!{c}38")
    fore(PL, 44, '={c}51+{c}48')
    fore(PL, 48, '={p}48*(1+{c}49)'); fore(PL, 49, 0.17, 0.18); fore(PL, 50, '={c}48/Operational!{c}12')
    fore(PL, 58, '={p}58*1.2'); fore(PL, 54, 0.30, 0.22)
    for c in FC: PL.Range(f'{c}54').NumberFormat = '0.0%'; PL.Range(f'{c}58').NumberFormat = '#,##0'
    fore(PL, 51, '=({p}51-{p}58)*(1+{c}54)+{c}58'); fore(PL, 53, '={c}51/Operational!{c}6')
    fore(PL, 74, 0.0108, 0.0112); fore(PL, 73, "={c}74*'Avg BS'!{c}31")
    fore(PL, 75, "={c}73/('Asset Quality'!{c}21-'Asset Quality'!{p}21)")
    fore(PL, 76, '={c}73-{c}79'); fore(PL, 80, 0.004); fore(PL, 79, '={c}80*(BS!{c}101-BS!{p}101)')
    fore(PL, 81, 0); fore(PL, 83, 0); fore(PL, 84, 0)
    fore(PL, 71, '={c}73+{c}81+{c}84+{c}83')
    fore(PL, 90, 0.255); fore(PL, 86, '={c}90*{c}85')
    fore(PL, 99, '={c}93/AVERAGE({p}100:{c}100)')
    fore(PL, 104, 1)
    PL.Range('L4').Value = '2027E'; PL.Range('M4').Value = '2028E'
    # quarterly side columns
    for c, q in (('O', 'W'), ('P', 'X')):
        for r, qr in ((5, 6), (7, 7), (9, 8), (12, 9), (15, 10), (17, 11), (29, 16), (44, 25), (71, 33), (86, 42)):
            PL.Range(f'{c}{r}').Formula = f'=+Qtrly!{q}{qr}'
    for r in (5, 7, 9, 12, 15, 17, 27, 29, 42, 44, 67, 71, 85, 86, 91):
        if r == 15:
            PL.Range('Q15').Formula = '=+L15-O15-P15'; PL.Range('S15').Formula = '=+Q15/2'

    # ============================================================== BS
    annual(BS, 6, 147)
    cap = th([3041233, 3122134, 3149000, 6667450, 6691625, 7445305, 7482671])
    esop = th([521240, 1031171, 413316, 440252, 627256, 1242350, 2407582])
    res = th([40205638, 58598853, 71577824, 102665735, 118276434, 162975162, 189844967])
    hist(BS, 6, cap); hist(BS, 11, esop); hist(BS, 12, res)
    reserves = {13: [6290463, 9217175, 12041761, 15611574, 19448371, 26923451, 33526587],   # statutory
                14: [1253000, 2023000, 3195992, 4345992, 5645992, 7445992, 9995992],         # special
                15: [12566577, 19252946, 20933573, 38057324, 38987848, 53300370, 55403457],  # premium
                16: [0, 0, 0, 0, 87674, 0, 0],
                17: [1125549, 809098, 1011487, 1183451, 1708478, 2417055, 2973186],
                19: [0, 0, 0, 0, 0, 187607, 187970],
                20: [96868, 385615, 570805, 596028, 669237, 1203625, 2521342],
                22: [0, 0, 0, 0, 0, 2110002, 1209007],
                24: [18873181, 26911019, 33824206, 42871366, 51728834, 69387060, 84027426]}
    for r, v in reserves.items(): hist(BS, r, th(v))
    label(BS, 'A22', 'Other reserves (AFS and amalgamation)')
    hist(BS, 30, O_BS['Current deposits'][:7]); hist(BS, 32, O_BS['Savings deposits'][:7])
    hist(BS, 28, O_BS['Deposits'][:7])
    for c in H:
        i = H.index(c)
        BS.Range(f'{c}8').Value = 10
        BS.Range(f'{c}7').Formula = f'={c}6/{c}8'
        BS.Range(f'{c}26').Formula = f'={c}6+{c}11+{c}12'
        BS.Range(f'{c}34').Formula = f'={c}32+{c}30'
        BS.Range(f'{c}31').Formula = f'=100%-{c}33'
        BS.Range(f'{c}33').Formula = f'={c}32/{c}34'
        BS.Range(f'{c}35').Formula = f'={c}34/{c}28'
        BS.Range(f'{c}37').Formula = f'={c}28-{c}34'
    # borrowings split
    hist(BS, 44, th([3100000, 0, 0, 0, 0, 0, 0]))
    hist(BS, 45, th([13195467, 3439092, 4854498, 3044959, 3130090, 4004404, 2854506]))
    hist(BS, 46, th([87057769, 66857865, 55053288, 59941562, 51663631, 112594620, 135860941]))
    for r in (47, 48, 49): hist(BS, r, [0] * 7)
    for c in H:
        BS.Range(f'{c}43').Formula = f'=SUM({c}44:{c}48)'; BS.Range(f'{c}40').Formula = f'={c}43+{c}49'
    # other liabilities
    hist(BS, 50, O_BS['Other liabilities & provisions'][:7])
    hist(BS, 52, th([292006, 968530, 1884695, 1927736, 1966188, 2108401, 3145125]))
    hist(BS, 53, [0] * 7)
    hist(BS, 54, th([3172803, 3338804, 2505483, 3667754, 4956049, 7434778, 8686143]))
    hist(BS, 57, th([1210314, 1881293, 2772650, 2709615, 2877734, 3846825, 4828620]))
    hist(BS, 59, [0] * 7)
    for r in (56, 61, 62, 63, 64): hist(BS, r, [0] * 7)
    label(BS, 'A56', 'Subordinate Debt Bonds (Tier II is within borrowings)')
    for c in H:
        BS.Range(f'{c}55').Formula = f'={c}54/{c}37'; BS.Range(f'{c}58').Formula = f'={c}57/{c}101'
        BS.Range(f'{c}60').Formula = f'={c}59/{c}127'
        BS.Range(f'{c}65').Formula = f'=+{c}50-{c}52-{c}53-{c}54-{c}56-{c}57-{c}59-{c}61-{c}62-{c}63-{c}64'
        BS.Range(f'{c}66').Formula = f'={c}26+{c}28+{c}40+{c}50+{c}10+{c}9'
    # assets
    hist(BS, 70, th([3256790, 4182772, 4536032, 5268885, 5358529, 4649586, 7211973]))
    hist(BS, 72, th([7239579, 11510706, 20148040, 83892045, 41021565, 81396635, 62520629]))
    hist(BS, 74, O_BS['Balances with banks & call money'][:7])
    gsec = th([76432096, 77807715, 110543135, 161553788, 212212139, 288897292, 323427575])
    shares = th([893210, 88106, 88106, 88106, 87530, 205805, 264885])
    debs = th([21379868, 22336920, 23877964, 13847380, 12018769, 32235689, 39854577])
    oth_inv = th([7976979, 7921398, 18555838, 25230825, 47015215, 57136449, 84389476])
    hist(BS, 89, gsec); hist(BS, 91, shares); hist(BS, 92, debs); hist(BS, 94, oth_inv)
    for r in (90, 93): hist(BS, r, [0] * 7)
    for c in H:
        BS.Range(f'{c}71').Formula = f'={c}70/{c}28'; BS.Range(f'{c}73').Formula = f'={c}72/{c}28'
        BS.Range(f'{c}75').Formula = f'={c}74/{c}28'
        BS.Range(f'{c}88').Formula = f'={c}89+{c}90+{c}91+{c}92+{c}93+{c}94'
        BS.Range(f'{c}76').Formula = f'={c}88'
        BS.Range(f'{c}77').Formula = f'={c}89+{c}97'; BS.Range(f'{c}79').Formula = f'={c}90+{c}98'
        BS.Range(f'{c}80').Formula = f'={c}91'; BS.Range(f'{c}81').Formula = f'={c}92'
        BS.Range(f'{c}83').Formula = f'=+{c}93'; BS.Range(f'{c}84').Formula = f'={c}94+{c}99'
        BS.Range(f'{c}78').Formula = f"={c}77/'Avg BS'!{c}7"
        BS.Range(f'{c}82').Formula = f'={c}81/{c}28'; BS.Range(f'{c}85').Formula = f'={c}84/{c}28'
    hist(BS, 101, O_BS['Advances (net)'][:7])
    hist(BS, 105, th([44202, 109588, 2473245, 94155, 433188, 191553, 302001]))
    hist(BS, 106, th([24919739, 37883647, 63375728, 105523215, 163595244, 224171485, 281391023]))
    hist(BS, 107, th([244960213, 308095907, 395103591, 478598071, 567598115, 846561807, 1061063286]))
    hist(BS, 110, th([261591546, 325023352, 418263584, 528842665, 642842852, 928124191, 1186093255]))
    hist(BS, 111, th([270177, 5658677, 8912662, 7981181, 7919009, 11746466, 18325526]))
    hist(BS, 112, th([8062431, 15407113, 33776318, 47391595, 80864686, 131054188, 138337529]))
    for c in H:
        BS.Range(f'{c}113').Formula = f'={c}112/{c}101'
        BS.Range(f'{c}103').Formula = f'={c}101/{c}28'
    for p, c in zip(H, H[1:]):
        BS.Range(f'{c}104').Formula = f'=({c}101-{p}101)/({c}28-{p}28)'
        BS.Range(f'{c}102').Formula = f'={c}101/{p}101-1'
    hist(BS, 114, O_BS['Fixed assets'][:7])
    prem_g = [589876, 632403, 630090, 630090, 630428, 630428, 630428]
    oth_g = [5999930, 7334352, 9980122, 12774709, 15240195, 18853319, 21100051]
    dep_a = [21776 + 2185450, 28334 + 3164687, 33396 + 4490109, 40090 + 6291832, 46784 + 7982504, 53481 + 11180007, 60178 + 12855459]
    cwip = [97401, 49951, 139006, 328517, 674589, 874393, 5548978]
    hist(BS, 115, th([a + b for a, b in zip(prem_g, oth_g)])); hist(BS, 116, th(prem_g)); hist(BS, 117, [0] * 7)
    hist(BS, 118, th(oth_g)); hist(BS, 119, th(dep_a)); hist(BS, 120, [0] * 7); hist(BS, 121, th(cwip))
    label(BS, 'A121', 'Capital WIP (memo, included in Fixed Assets)')
    hist(BS, 124, O_BS['Other assets'][:7])
    label(BS, 'A123', 'FA per touchpoint'); label(BS, 'A125', 'Per touchpoint')
    for c in AN:
        BS.Range(f'{c}123').Formula = f'={c}114/Operational!{c}6'
        BS.Range(f'{c}127').Formula = f'={c}124+{c}114+{c}101+{c}76+{c}74+{c}70+{c}72'
        BS.Range(f'{c}128').Formula = f'={c}79+{c}77+{c}81+{c}84+{c}74+{c}101'
        BS.Range(f'{c}129').Formula = f'={c}128/{c}127'
        BS.Range(f'{c}132').Formula = f'=ROUND({c}127-{c}66,1)'
        BS.Range(f'{c}27').Formula = f'={c}26-{c}21'
    for c in H: BS.Range(f'{c}125').Formula = f'={c}124/Operational!{c}6'
    for p, c in zip(AN, AN[1:]):
        BS.Range(f'{c}29').Formula = f'={c}28/{p}28-1'; BS.Range(f'{c}36').Formula = f'={c}34/{p}34-1'
        BS.Range(f'{c}38').Formula = f'={c}37/{p}37-1'; BS.Range(f'{c}41').Formula = f'={c}40/{p}40-1'
        BS.Range(f'{c}51').Formula = f'={c}50/{p}50-1'; BS.Range(f'{c}67').Formula = f'={c}66/{p}66-1'
        BS.Range(f'{c}126').Formula = f'={c}124/{p}124-1'
    for c in AN: BS.Range(f'{c}42').Formula = f'={c}40/{c}101'
    cont = {137: [164982, 188660, 365158, 505202, 708036, 282287, 386450],
            138: [0, 0, 0, 0, 49245, 15948456, 56437715],
            140: [7538833, 6728556, 14651112, 25445403, 32754066, 41363420, 54010707],
            142: [116577, 318662, 711914, 896859, 835973, 2408753, 1225477],
            143: [0] * 7,
            144: [0, 0, 0, 0, 0, 0, 5189670]}
    for r, v in cont.items(): hist(BS, r, th(v))
    hist(BS, 135, th([13600492, 12208441, 21076078, 34985941, 48062523, 73696012, 130473431]))
    for c in H:
        BS.Range(f'{c}136').Formula = f'={c}135/{c}127'
        BS.Range(f'{c}139').Formula = f'={c}138/{c}127'
        BS.Range(f'{c}141').Formula = f"={c}140/'Avg BS'!{c}31"
        BS.Range(f'{c}145').Formula = f'=+{c}135-{c}137-{c}138-{c}140-{c}142-{c}143-{c}144'
    label(BS, 'A144', 'Liability on account of derivatives contracts')
    clear(BS, 'A149:N188')
    # ---- forecast
    fore(BS, 6, 7525, 7555); fore(BS, 7, '={c}6/{c}8'); fore(BS, 8, 10)
    fore(BS, 11, '={p}11+700')
    label(BS, 'A25', 'memo: share premium added on ESOP exercise (forecast input)'); fore(BS, 25, 2700, 2500)
    for c in FC: BS.Range(f'{c}25').NumberFormat = '#,##0'
    fore(BS, 12, '={p}12+PL!{c}110+{c}25'); fore(BS, 26, '={c}6+{c}11+{c}12')
    fore(BS, 28, '={p}28*(1+{c}29)'); fore(BS, 29, 0.265, 0.25)
    fore(BS, 35, 0.29, 0.295); fore(BS, 31, '={c}30/{c}34'); fore(BS, 30, '=0.062*{c}28')
    fore(BS, 33, '={c}32/{c}34'); fore(BS, 32, '={c}34-{c}30'); fore(BS, 34, '={c}35*{c}28'); fore(BS, 37, '={c}28-{c}34')
    fore(BS, 40, 155000, 175000)
    fore(BS, 50, '={p}50*(1+{c}51)'); fore(BS, 51, 0.19, 0.25)
    fore(BS, 52, '=+{c}50-{c}53-{c}54-{c}56-{c}57-{c}59'); fore(BS, 53, '=+{p}53'); fore(BS, 54, '=+{c}37*{c}55')
    fore(BS, 55, '=+{p}55'); fore(BS, 56, '=+{p}56'); fore(BS, 57, '=+{p}57+PL!{c}79'); fore(BS, 58, '=+{c}57/{c}101')
    fore(BS, 59, '=+{c}60*{c}127'); fore(BS, 60, '=+{p}60')
    fore(BS, 65, '=+{c}50-{c}52-{c}53-{c}54-{c}56-{c}57-{c}59-{c}61-{c}62-{c}63-{c}64')
    fore(BS, 66, '={c}26+{c}28+{c}40+{c}50+{c}10+{c}9')
    fore(BS, 101, '={p}101*(1+{c}102)'); fore(BS, 102, 0.255, 0.24); fore(BS, 103, '={c}101/{c}28')
    fore(BS, 104, '=({c}101-{p}101)/({c}28-{p}28)')
    fore(BS, 74, '={c}75*{c}28'); fore(BS, 75, 0.01)
    label(BS, 'A86', 'Forecast driver: investments as % of deposits'); fore(BS, 86, 0.27)
    for c in FC: BS.Range(f'{c}86').NumberFormat = '0.0%'
    for p, c in zip(H, H[1:7]): pass
    for c in H: BS.Range(f'{c}86').Formula = f'={c}76/{c}28'; BS.Range(f'{c}86').NumberFormat = '0.0%'
    fore(BS, 76, '={c}28*{c}86'); fore(BS, 77, '={c}76*{p}77/{p}76'); fore(BS, 79, '=0')
    fore(BS, 80, '={p}80'); fore(BS, 81, '={c}76*{p}81/{p}76'); fore(BS, 83, '=0'); fore(BS, 84, '={c}76-{c}77-{c}80-{c}81')
    fore(BS, 78, "={c}77/'Avg BS'!{c}7"); fore(BS, 82, '={c}81/{c}28'); fore(BS, 85, '={c}84/{c}28')
    fore(BS, 114, '={p}114*1.2', '={p}114*1.18'); fore(BS, 124, '={p}124*1.25', '={p}124*1.23')
    fore(BS, 125, '={c}124/Operational!{c}6')
    fore(BS, 70, '={c}71*{c}28'); fore(BS, 71, '={p}71')
    fore(BS, 72, '={c}66-{c}70-{c}74-{c}76-{c}101-{c}114-{c}124'); fore(BS, 73, '={c}72/{c}28')
    fore(BS, 135, '=+{c}127*{c}136'); fore(BS, 136, '={p}136'); fore(BS, 137, '=+{p}137'); fore(BS, 138, '={c}139*{c}127')
    fore(BS, 139, '={p}139'); fore(BS, 140, "={c}141*'Avg BS'!{c}31"); fore(BS, 141, '={p}141')
    for r in (142, 143, 144): fore(BS, r, '={p}%d' % r)
    fore(BS, 145, '=+{c}135-{c}137-{c}138-{c}140-{c}142-{c}143-{c}144')
    BS.Range('L4').Value = '2027E'; BS.Range('M4').Value = '2028E'
    BS.Range('N28').Formula = '=+Qtrly!X140'; BS.Range('N35').Formula = '=+Qtrly!X144'
    BS.Range('N40').Formula = '=+Qtrly!X54'; BS.Range('N76').Formula = '=+Qtrly!X162'
    clear(BS, 'N29'); clear(BS, 'N36')

    # ============================================================== Asset quality
    annual(AQ, 6, 44)
    clear(AQ, 'B46:M122'); clear(AQ, 'N6:S44')
    tw = cr([2.05, 0, 62.12, 100.99, 326.50, 1056.63, 1478.96])
    hist(AQ, 6, [4701.4] + [None] * 6)
    hist(AQ, 7, cr([617.03, 1285.78, 1442.12, 1239.88, 1698.19, 3796.07, 4050.77]))
    hist(AQ, 11, cr([525.73, 96.52, 1723.23, 931.57, 816.94, 1252.07, 1509.27]))
    hist(AQ, 13, cr([56.53, 29.60, 109.73, 60.89, 220.15, 332.74, 572.95]))
    hist(AQ, 15, cr([47.13, 114.61, 187.61, 190.49, 405.01, 1171.17, 1689.95]))
    hist(AQ, 17, tw); hist(AQ, 18, cr([0, 0, 0, 0, 0, 199.54, 0]))
    label(AQ, 'A15', 'Write offs (technical + other)'); label(AQ, 'A17', '  of which technical write offs (memo)')
    label(AQ, 'A18', 'Added on amalgamation (Fincare SFB)')
    for p, c in zip(AN, AN[1:]):
        AQ.Range(f'{c}6').Formula = f'={p}19'
    for c in AN:
        AQ.Range(f'{c}9').Formula = f'={c}11+{c}13+{c}15'
        AQ.Range(f'{c}19').Formula = f'={c}6+{c}7-{c}9+{c}18'
        AQ.Range(f'{c}10').Formula = f'={c}9/{c}6'
        AQ.Range(f'{c}20').Formula = f'={c}19/{c}21'
        AQ.Range(f'{c}21').Formula = f'={c}29+({c}19-{c}27)'
        AQ.Range(f'{c}28').Formula = f'={c}27/BS!{c}101'
        AQ.Range(f'{c}29').Formula = f'=BS!{c}101'
        AQ.Range(f'{c}39').Formula = f'=({c}19-{c}27)/{c}19'
        AQ.Range(f'{c}49').Formula = f'={c}19'
    for p, c in zip(AN, AN[1:]):
        AQ.Range(f'{c}8').Formula = f'={c}7/{p}29'
        AQ.Range(f'{c}22').Formula = f'=({c}7-{c}11-{c}13)/{p}29'
        AQ.Range(f'{c}24').Formula = f'={p}27'
        AQ.Range(f'{c}32').Formula = f'={p}37'
    for c in H:
        for r, n in ((12, 11), (14, 13), (16, 15)): AQ.Range(f'{c}{r}').Formula = f'={c}{n}/{c}6'
    label(AQ, 'A8', 'Slippage ratio (on opening net advances)')
    for r in (12, 14, 16):
        label(AQ, f'A{r}', '% of opening GNPAs')
    nnpa = O_AQ['Net NPA'][:7]
    hist(AQ, 27, nnpa)
    AQ.Range('E24').Value = 2945.0
    for p, c, v0 in zip([2945.0] + nnpa[:-1], H, [None] * 7):
        pass
    adds = cr([402.65, None, None, None, None, None, None]); reds = cr([479.85, None, None, None, None, None, None])
    AQ.Range('E25').Value = 4026.5; AQ.Range('E26').Value = 4798.5
    for p, c in zip(H, H[1:]):
        AQ.Range(f'{c}25').ClearContents(); AQ.Range(f'{c}26').Formula = f'={c}24-{c}27'
        AQ.Range(f'{c}26').ClearContents()
    label(AQ, 'A25', 'Additions during the year (FY20 only)'); label(AQ, 'A26', 'Reductions during the year (FY20 only)')
    AQ.Range('E32').Value = 1756.4; AQ.Range('E33').Value = 2143.8; AQ.Range('E35').Value = 1495.4
    for p, c in zip(H, H[1:]):
        AQ.Range(f'{c}35').Formula = f'={c}15'
        AQ.Range(f'{c}37').Formula = f'={c}19-{c}27'
        AQ.Range(f'{c}33').Formula = f'={c}37-{c}32+{c}35'
        AQ.Range(f'{c}34').Formula = f'={c}33/AVERAGE({p}19:{c}19)'
        AQ.Range(f'{c}36').Formula = f'={c}35/{c}32'
    AQ.Range('E34').Formula = '=E33/E19'; AQ.Range('E36').Formula = '=E35/E32'
    AQ.Range('E37').Formula = '=E19-E27'
    label(AQ, 'A33', 'Provisions made during the year (balancing figure for actuals)')
    label(AQ, 'A40', 'PCR including technical write offs (reported)')
    for c, v in zip(['H', 'I', 'J', 'K'], [0.7831, 0.7590, 0.8440, 0.8479]): AQ.Range(f'{c}40').Value = v; AQ.Range(f'{c}40').NumberFormat = '0.0%'
    for c in AN:
        AQ.Range(f'{c}41').Formula = f'={c}19-{c}27-{c}37'; AQ.Range(f'{c}42').Formula = f'=ROUND({c}41,1)'
    for c, v in zip(['G', 'H', 'I', 'J', 'K'], [410] * 5): AQ.Range(f'{c}43').Value = v
    label(AQ, 'A43', 'Floating provisions (deducted in net NPA)')
    # forecast
    fore(AQ, 8, 0.032, 0.031); fore(AQ, 7, '={c}8*{p}21')
    fore(AQ, 12, 0.22); fore(AQ, 14, 0.09); fore(AQ, 16, 0.22)
    for c in FC:
        for r in (12, 14, 16): AQ.Range(f'{c}{r}').NumberFormat = '0.0%'
        AQ.Range(f'{c}8').NumberFormat = '0.00%'
    label(AQ, 'A12', '% of opening GNPAs (forecast: % of opening + additions)')
    fore(AQ, 11, '={c}12*({c}6+{c}7)'); fore(AQ, 13, '={c}14*({c}6+{c}7)'); fore(AQ, 15, '={c}16*({c}6+{c}7)')
    fore(AQ, 18, 0)
    fore(AQ, 39, 0.60, 0.62); fore(AQ, 27, '={c}19*(1-{c}39)'); fore(AQ, 37, '={c}19-{c}27'); fore(AQ, 35, '={c}15')
    fore(AQ, 32, '={c}0') if False else None
    for p, c in zip(['K', 'L'], FC):
        AQ.Range(f'{c}32').Formula = f'={p}19-{p}27'
    fore(AQ, 33, '={c}37-{c}32+{c}35')
    fore(AQ, 34, '={c}33/AVERAGE({p}19:{c}19)'); fore(AQ, 36, '={c}35/{c}32')
    AQ.Range('N4').Value = 'Q1FY27'; AQ.Range('O4').Value = 'Q2FY27'; AQ.Range('P4').ClearContents(); AQ.Range('R4').Value = 'H2FY27E implied'
    for c, q in (('N', 'W'), ('O', 'X')):
        for r, qr in ((7, 200), (9, 201), (15, 205), (19, 179), (20, 180), (28, 182), (33, 33), (39, 184)):
            AQ.Range(f'{c}{r}').Formula = f'=+Qtrly!{q}{qr}'
    for r in (7, 9, 15): AQ.Range(f'R{r}').Formula = f'=+L{r}-N{r}-O{r}'
    for c in 'NO':
        for r in (20, 28, 39): AQ.Range(f'{c}{r}').NumberFormat = '0.00%'
    # asset classification
    label(AQ, 'A46', 'Standard assets (gross)')
    for c in AN: AQ.Range(f'{c}46').Formula = f'={c}21-{c}19'; AQ.Range(f'{c}50').Formula = f'={c}49/{c}21'
    hist(AQ, 51, cr([251.24, 1248.62, 463.74, 560.14, 844.53, 1922.93, 1953.28]))
    hist(AQ, 52, cr([193.91, 232.14, 458.57, 416.68, 387.77, 540.33, 757.24]))
    hist(AQ, 55, cr([12.63, 22.07, 2.07, 4.49, 5.10, 13.77, 45.12]))
    label(AQ, 'A52', 'Doubtful assets (all buckets)'); AQ.Rows('53:54').Hidden = True
    for c in H:
        AQ.Range(f'{c}56').Formula = f'={c}51+{c}52+{c}55'
        AQ.Range(f'{c}58').Formula = f'=BS!{c}101'
        AQ.Range(f'{c}57').Formula = f'={c}56/{c}58'
    label(AQ, 'A56', 'Total non-performing assets (classification)'); label(AQ, 'A57', '% of net advances')
    std = th([1210314, 1881293, 2772650, 2709615, 2877734, 3846825, 4828620])
    hist(AQ, 65, std)
    for p, c in zip(H, H[1:]):
        AQ.Range(f'{c}62').Formula = f'={p}65'
        AQ.Range(f'{c}63').Formula = f'=MAX({c}65-{c}62,0)'; AQ.Range(f'{c}64').Formula = f'=MAX({c}62-{c}65,0)'
    clear(AQ, 'A114:A115')
    for r, a, b in ((119, 516.20, 546.71), (120, 189.43, 277.55), (121, 1149.32, 1343.29), (122, 622.08, 588.09)):
        AQ.Range(f'J{r}').Value = a * 10; AQ.Range(f'K{r}').Value = b * 10
        AQ.Range(f'J{r}').NumberFormat = '#,##0'; AQ.Range(f'K{r}').NumberFormat = '#,##0'
    label(AQ, 'A118', 'Sector wise gross NPAs (Rs mn; disclosed FY25-FY26)')
    AQ.Rows('71:111').Hidden = True

    # ============================================================== Advances analysis
    annual(ADV, 6, 160)
    for c in AN:
        ADV.Range(f'{c}7').Formula = f"='Asset Quality'!{c}19"
        ADV.Range(f'{c}8').Formula = f'={c}7+{c}6'
        for r, a in zip((26, 28, 29, 30, 31), (51, 52, 53, 54, 55)): ADV.Range(f'{c}{r}').Formula = f"='Asset Quality'!{c}{a}"
        ADV.Range(f'{c}27').Formula = f'={c}28+{c}29+{c}30'
    label(ADV, 'A28', 'Doubtful (all buckets)'); ADV.Rows('29:30').Hidden = True
    for r in (15, 19, 21, 23):
        for c in H: ADV.Range(f'{c}{r}').Formula = {15: f'={c}14/{c}$6', 19: f'={c}18/{c}6', 21: f'={c}20/{c}6', 23: f'={c}22/{c}$6'}[r]
    ADV.Rows('34:39').Hidden = False
    pri = th([200127151, 243389369, 327069821, 347322194, 455558390, 650626204, 791861546])
    pub = th([36485, 0, 0, 2500000, 2500000, 2431233, 2151477])
    bnk = th([380536, 5423021, 3013090, 710015, 699157, 5428515, 1585410])
    oth = th([69379982, 97276752, 130869653, 233683232, 272869000, 412438893, 547157877])
    for r, v in ((36, pri), (37, pub), (38, bnk), (39, oth)):
        hist(ADV, r, v)
        for c in H: ADV.Range(f'{c}{r}').NumberFormat = '#,##0'
    for c in H:
        ADV.Range(f'{c}34').Formula = f'=SUM({c}36:{c}39)'; ADV.Range(f'{c}35').Formula = f'={c}34/{c}6'
        ADV.Range(f'{c}34').NumberFormat = '#,##0'; ADV.Range(f'{c}35').NumberFormat = '0.0%'
    ADV.Rows('40:46').Hidden = True
    mat = {'F': [16.97, 454.41, 579.55, 361.79, 825.03, 919.59, 2417.18, 4530.84, 13380.38, 5622.26, 5500.91],
           'G': [5.08, 277.13, 1182.72, 555.22, 1532.40, 1286.11, 3097.81, 5661.52, 18174.19, 6986.15, 7336.93],
           'H': [8.71, 269.90, 633.59, 650.95, 1435.43, 1687.39, 3617.38, 7132.74, 24231.70, 9010.26, 9743.48],
           'I': [20.26, 239.42, 759.18, 653.63, 1859.70, 2018.48, 4414.14, 8391.75, 32610.67, 11407.33, 10788.09],
           'J': [93.45, 580.36, 1587.12, 2328.64, 3027.83, 3017.87, 7688.34, 13662.59, 43018.76, 16567.62, 15519.90],
           'K': [642.40, 1489.95, 2833.73, 1773.63, 3425.96, 3500.90, 8471.32, 19731.22, 56971.01, 17949.89, 17485.62]}
    for c, m in mat.items():
        vals = [sum(m[0:4]), sum(m[4:6])] + m[6:]
        for r, v in zip(range(50, 57), vals): ADV.Range(f'{c}{r}').Value = v * 10
    for c in AN: ADV.Range(f'{c}49').Formula = f'=BS!{c}101'; ADV.Range(f'{c}62').Formula = f'={c}49'
    clear(ADV, 'B58:M61')
    for p, c in zip(H[1:], H[2:]):
        ADV.Range(f'{c}58').Formula = f'={p}49'
        ADV.Range(f'{c}60').Formula = f'=SUM({p}50:{p}53)'
        ADV.Range(f'{c}61').Formula = f'={c}60/{c}58'
        ADV.Range(f'{c}59').Formula = f'={c}62-{c}58+{c}60'
    for p, c in zip(['K', 'L'], FC):
        ADV.Range(f'{c}58').Formula = f'={p}49'
        ADV.Range(f'{c}61').Formula = f'={p}61'
        ADV.Range(f'{c}60').Formula = f'={c}61*{p}49'
        ADV.Range(f'{c}59').Formula = f'={c}62-{c}58+{c}60'
    for c in AN: ADV.Range(f'{c}67').Formula = f'=Yields!{c}7'
    clear(ADV, 'B68:M147')
    for c in H: ADV.Range(f'{c}77').Formula = f'=+PL!{c}7'
    for c in FC: ADV.Range(f'{c}77').Formula = f"=+{c}67*'Avg BS'!{c}31"
    label(ADV, 'A77', 'Interest on advances')
    ADV.Rows('64:65').Hidden = True; ADV.Rows('68:76').Hidden = True; ADV.Rows('79:147').Hidden = True
    clear(ADV, 'A150:A161')
    label(ADV, 'A148', 'Advances composition (gross loan portfolio mix applied to net advances)')
    mix = [('Retail secured', 87), ('Commercial banking', 89), ('Inclusive banking (MFI)', 91), ('Others incl. cards & PL', None)]
    ymap = dict(zip(AN, ['J', 'K', 'L', 'M', 'N', 'R', 'V', 'V', 'V']))
    r = 150
    for nm, qr in mix:
        label(ADV, f'A{r}', nm); label(ADV, f'A{r+1}', '% of advances')
        for c in AN:
            q = ymap[c]
            if qr: ADV.Range(f'{c}{r+1}').Formula = f'=Qtrly!{q}{qr}/Qtrly!{q}115'
            else: ADV.Range(f'{c}{r+1}').Formula = f'=1-{c}151-{c}153-{c}155'
            ADV.Range(f'{c}{r}').Formula = f'={c}{r+1}*{c}$149'
            ADV.Range(f'{c}{r}').NumberFormat = '#,##0'; ADV.Range(f'{c}{r+1}').NumberFormat = '0.0%'
        r += 2
    ADV.Rows('150:157').Hidden = False; ADV.Rows('158:168').Hidden = True

    # ============================================================== Average BS
    annual(AVG, 6, 43)
    for p, c in zip(['D'] + AN[:-1], AN):
        AVG.Range(f'{c}14').Formula = f'=AVERAGE(BS!{p}56:{c}56)'

    # ============================================================== Borrowings (cols I..Q = FY20..FY28E)
    BC = list('IJKLMNOPQ')
    for c, a in zip(BC, AN):
        pa = chr(ord(a) - 1)
        for r in (5, 8, 9, 11, 12): BOR.Range(f'{c}{r}').ClearContents()
        if a != 'E':
            BOR.Range(f'{c}5').Formula = f'=BS!{a}28-BS!{pa}28'
            BOR.Range(f'{c}8').Formula = f'=(BS!{a}101-BS!{pa}101)+(BS!{a}81-BS!{pa}81)'
            BOR.Range(f'{c}9').Formula = f'={c}5-({c}6*{c}5)-({c}7*{c}5)'
            BOR.Range(f'{c}11').Formula = f'={c}8-{c}9'
            BOR.Range(f'{c}12').Formula = f'={c}11'
    clear(BOR, 'B5:H12'); clear(BOR, 'I10:Q10'); clear(BOR, 'F15:Q30'); clear(BOR, 'A10:A10')
    label(BOR, 'A14', 'Indicative funding gap only; borrowings on the BS tab are a separate input.')
    BOR.Columns('B:H').Hidden = True

    # ============================================================== Subordinated debt
    clear(SUB, 'A5:E13'); clear(SUB, 'F5:Q13')
    label(SUB, 'A5', 'Tier II debt (total, Borrowings schedule)'); label(SUB, 'B5', 'Instrument-wise detail not compiled')
    label(SUB, 'A13', 'Total')
    tier2 = cr([695, 615, 500, 1000, 1000, 2104, 1504])
    for c, v in zip(list('IJKLMNO'), tier2): SUB.Range(f'{c}5').Value = v
    SUB.Range('P5').Formula = '=O5'; SUB.Range('Q5').Formula = '=P5'
    for c in BC: SUB.Range(f'{c}13').Formula = f'={c}5'; SUB.Range(f'{c}5').NumberFormat = '#,##0'
    for c, a in zip(BC, AN):
        SUB.Range(f'{c}16').Formula = f'=BS!{a}40'
        SUB.Range(f'{c}17').Formula = f'=+PL!{a}24'
    for p, c in zip(BC, BC[1:]): SUB.Range(f'{c}18').Formula = f'={c}17/AVERAGE({p}16:{c}16)'
    SUB.Range('I18').ClearContents()
    label(SUB, 'A17', 'Other interest (refinance, Tier II, others)')
    SUB.Columns('F:H').Hidden = True

    # ============================================================== Resource costs
    annual(RC, 6, 20)
    for c in AN:
        RC.Range(f'{c}6').Formula = f'=PL!{c}17'; RC.Range(f'{c}7').Formula = f'=PL!{c}19'
        RC.Range(f'{c}8').Formula = f'=PL!{c}22'; RC.Range(f'{c}9').Formula = f'=PL!{c}24'
        RC.Range(f'{c}16').Value = 0.05
        RC.Range(f'{c}19').Formula = f'={c}16*{c}13'
        RC.Range(f'{c}20').Formula = f'={c}7-{c}19'
        RC.Range(f'{c}17').Formula = f'={c}20/{c}14'
    for p, c in zip(['E'] + AN[:-1], AN):
        for r, b in ((12, 30), (13, 32), (14, 37)):
            RC.Range(f'{c}{r}').Formula = f'=AVERAGE(BS!{p}{b}:{c}{b})'
    label(RC, 'A16', 'Savings Deposits Rate (assumed 5.0%)'); label(RC, 'A17', 'Term Deposits Rate (implied)')

    # ============================================================== Yields
    annual(YL, 7, 15)
    fore(YL, 7, 0.131); fore(YL, 8, 0.067); fore(YL, 11, 0.0609, 0.0622)
    YL.Range('E15').ClearContents()
    for c in AN: YL.Range(f'{c}4').Formula = f'=BS!{c}4'
    label(YL, 'A16', 'Memo: reported NIM (bank basis)')
    for c, v in (('I', 0.0545), ('J', 0.0594), ('K', 0.0565)): YL.Range(f'{c}16').Value = v; YL.Range(f'{c}16').NumberFormat = '0.00%'

    # ============================================================== Capital analysis
    clear(CAP, 'B6:N21')
    t1 = cr([None, 6024.36, 7171.70, 10568.91, 11972.37, 16339.28, 19590.83])
    t2 = cr([None, 513.52, 472.39, 878.62, 800.80, 1726.26, 2117.74])
    rwa = cr([None, 27972.82, 36416.69, 48519.30, 63684.83, 90072.23, 116233.98])
    hist(CAP, 11, t1); hist(CAP, 12, t2); hist(CAP, 14, rwa)
    CAP.Range('E7').Value = 0.1836; CAP.Range('E8').Value = 0.0363
    for c in AN:
        CAP.Range(f'{c}6').Formula = f'={c}7+{c}8'
        CAP.Range(f'{c}16').Formula = f'=BS!{c}66'
        if c != 'E':
            CAP.Range(f'{c}7').Formula = f'={c}11/{c}14'; CAP.Range(f'{c}8').Formula = f'={c}12/{c}14'
            CAP.Range(f'{c}10').Formula = f'={c}11+{c}12'
    for c in 'FGHIJK': CAP.Range(f'{c}18').Formula = f'={c}14/{c}16'
    for p, c in zip(AN, AN[1:]):
        CAP.Range(f'{c}17').Formula = f'={c}16/{p}16-1'
        if p != 'E': CAP.Range(f'{c}15').Formula = f'={c}14/{p}14-1'
    fore(CAP, 11, '={p}11+(BS!{c}26-BS!{p}26)-(BS!{c}11-BS!{p}11)-1000'); fore(CAP, 12, 21000, 23000)
    fore(CAP, 18, 0.60); fore(CAP, 14, '={c}16*{c}18')
    for r, q in ((6, 226), (7, 227), (8, 228)): CAP.Range(f'N{r}').Formula = f'=+Qtrly!X{q}'; CAP.Range(f'N{r}').NumberFormat = '0.00%'
    CAP.Range('N4').Value = 'Q2FY27'
    clear(CAP, 'A21');

    # ============================================================== Operational
    clear(OPS, 'B5:M13')
    tp = [647, 744, 919, 1027, 1074, 2456, 2790, 3300, 3750]
    emp = [17112, 22484, 27817, 28320, 29738, 50946, 59207, 66500, 74000]
    put(OPS, 6, AN, tp); put(OPS, 12, AN, emp)
    for p, c in zip(AN, AN[1:]): OPS.Range(f'{c}5').Formula = f'={c}6-{p}6'
    for c in AN: OPS.Range(f'{c}13').Formula = f'={c}12/{c}6'
    label(OPS, 'A6', 'Touchpoints'); label(OPS, 'A13', 'Employees / touchpoint'); label(OPS, 'A5', 'Net additions')
    clear(OPS, 'A7')

    # ============================================================== Ratios
    annual(RA, 9, 142)
    clear(RA, 'B144:M144')
    for c in AN:
        RA.Range(f'{c}24').Formula = f'=BS!{c}11+BS!{c}12'
        RA.Range(f'{c}118').Formula = f'=BS!{c}7*2' if c in 'EFG' else f'=BS!{c}7'
        RA.Range(f'{c}119').Formula = f'=PL!{c}99'
        RA.Range(f'{c}144').Formula = f'=ROUND({c}142-{c}128,6)'
        RA.Range(f'{c}99').Formula = f'=(BS!{c}101+BS!{c}28)/Operational!{c}6'
    label(RA, 'A24', 'Reserves (incl. ESOP outstanding)'); label(RA, 'A99', 'Business per touchpoint (Rs mn)')
    label(RA, 'A101', 'Profit per touchpoint (Rs mn)'); label(RA, 'A103', 'CASA per touchpoint (Rs mn)')
    label(RA, 'A118', 'Shares in issue (mn; FY20-22 adjusted for 1:1 bonus)')
    label(RA, 'A119', 'EPS (Rs; actuals = reported basic, bonus adjusted)')
    for r in (15, 19, 11, 13): pass
    RA.Rows('73:80').Hidden = False; RA.Rows('73').Hidden = True
    # growth columns need a previous year
    for r in list(range(40, 51)) + list(range(54, 69)) + [95, 120]:
        RA.Range(f'E{r}').ClearContents()
    RA.Range('E129').ClearContents()
    RA.Range('J5').Value = 962.5
    RA.Range('J6').Formula = "=+M125*Valuation!$H$5"
    RA.Range('J7').Formula = '=+J6/J5-1'
    RA.Range('T5').Formula = '=+J5*M118'; RA.Range('T6').Formula = '=+J6*M118'
    clear(RA, 'B150:M163')
    RA.Range('C150').Value = 'Financials'; RA.Range('H150').Value = 'P/ABV '; RA.Range('I150').Value = 'ROA'; RA.Range('J150').Value = 'ROE '
    RA.Range('H151').Value = 'x'; RA.Range('I151').Value = '%'; RA.Range('J151').Value = '%'
    for r, c in zip(range(155, 164), AN):
        RA.Range(f'C{r}').Value = ['FY20', 'FY21', 'FY22', 'FY23', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E'][r - 155]
        RA.Range(f'H{r}').Formula = f'={c}126'; RA.Range(f'I{r}').Formula = f'={c}140'; RA.Range(f'J{r}').Formula = f'={c}142'
    RA.Rows('152:154').Hidden = True
    clear(RA, 'B165:T169'); clear(RA, 'A165:A169')

    # ============================================================== Quarterly
    qpat = {r: Q.Range(f'X{r}').FormulaR1C1 for r in range(5, 229) if is_pure(Q, f'X{r}')}
    Q.Range('J5:X229').ClearContents(); Q.Range('J231:X239').ClearContents()
    Q.Range('AA1:DC239').ClearContents()
    Q.Range('B5:I239').ClearContents()
    Q.Columns('B:I').Hidden = True
    Q.Rows('46:48').Hidden = False
    interest = [(3091.98, 543.10, 13.79, 120.17), (3279.63, 508.20, 14.81, 107.97), (3441.21, 568.52, 18.56, 85.18), (3555.53, 618.36, 21.98, 74.73),
                (3664.91, 644.96, 17.04, 51.52), (3786.23, 644.39, 29.53, 51.12), (4016.36, 650.04, 23.40, 37.66), (4243.60, 707.81, 22.58, 45.16),
                (4510.48, 750.60, 23.53, 18.13), (4746.55, 808.83, 36.64, 19.79)]
    # IntExp, OtherInc, Employee, OtherOpex, Provisions, Tax, PAT
    pnl = [(1848, 509, 790, 688, 283, 166, 503), (1936, 638, 785, 695, 373, 188, 571), (2091, 618, 755, 682, 502, 175, 528), (2177, 761, 817, 745, 635, 153, 504),
           (2334, 811, 866, 678, 533, 198, 581), (2367, 713, 919, 729, 481, 168, 561), (2386, 724, 999, 851, 331, 216, 668), (2437, 731, 1045, 917, 269, 250, 832),
           (2607, 689, 1064, 885, 371, 268, 796), (2792, 770, 1094, 983, 359, 297, 858)]
    # loan fee, banking fee, card, TB/forex/misc, treasury
    oinc = [(230, 142, 101, 18, 19), (272, 172, 98, 27, 68), (288, 155, 93, 36, 46), (336, 227, 58, 37, 102), (262, 157, 57, 35, 300),
            (319, 223, 56, 36, 79), (342, 249, 65, 40, 27), (375, 242, 85, 45, -17), (344, 186, 99, 51, 9), (375, 215, 94, 53, 34)]
    # SHF, deposits, borrowings, other liab, cash&bank, inv, adv, FA, other assets
    bsq = [(15516, 97290, 8931, 4205, 5608, 27315, 89652, 911, 2457), (16041, 109693, 8777, 4318, 8506, 31861, 94838, 920, 2704),
           (16602, 112260, 9988, 4195, 6231, 33613, 99559, 914, 2727), (17166, 124269, 11660, 4751, 9466, 37848, 107092, 912, 2527),
           (17800, 127696, 10649, 4668, 8510, 38344, 109834, 1276, 2850), (18316, 132509, 10319, 4397, 7305, 38382, 115705, 1322, 2828),
           (19085, 138415, 12022, 4530, 6576, 39793, 123420, 1378, 2886), (19974, 152661, 13872, 5291, 8523, 44794, 134276, 1436, 2768),
           (20885, 157727, 13419, 5093, 8483, 45793, 138572, 1473, 2803), (21810, 170460, 14239, 5295, 10865, 47530, 148508, 1543, 3358)]
    capital = [74315.92, 74353.73, 74423.29, 74453.05, 74519.30, 74611.72, 74718.07, 74826.71, 74897.20, 75136.85]
    rep = [(14.4, 7.03, 6.0), (14.4, 7.04, 6.1), (14.4, 7.06, 5.9), (14.4, 7.14, 5.8), (14.1, 7.08, 5.4), (13.9, 6.83, 5.5), (13.8, 6.61, 5.7),
           (13.8, 6.49, 6.0), (13.7, 6.48, 5.9), (13.6, 6.41, 5.8)]
    crar = [(None, None), (19.8, None), (18.01, None), (20.1, 18.1), (20.0, 18.2), (20.0, 18.1), (19.0, 17.1), (18.7, 16.9), (18.9, 17.1), (18.5, 16.8)]
    # open, add, reductions, w/o, GNPA, NNPA, GNPA%, NNPA%, PCR incl
    npa = [(1437, 543, 367, None, 1613, 563, 1.78, 0.63, 84), (1613, 736, 447, None, 1902, 707, 1.98, 0.75, 82), (1902, 956, 522, None, 2336, 906, 2.31, 0.91, 80),
           (2336, 894, 752, None, 2477, 791, 2.28, 0.74, 84), (2477, 1027, 753, 435, 2751, 971, 2.47, 0.88, 83), (2751, 908, 824, 433, 2835, 1016, 2.41, 0.88, 84),
           (2835, 791, 746, None, 2881, 1091, 2.30, 0.88, 83), (2881, 659, 784, 259, 2756, 990, 2.03, 0.74, 85), (2756, 798, 605, 240, 2948, 1060, 2.10, 0.76, 85),
           (2948, 906, 866, 469, 2988, 1205, 1.99, 0.81, 83)]
    casa = [(4736, 27299), (5981, 29540), (5644, 28758), (6997, 29256), (None, None, 37241), (None, None, 38963), (7404, 32543), (9359, 33998), (8498, 36902), (11693, 38595)]
    emps = [46600, 48000, 49100, 50900, 53200, 57800, 59900, 59207, None, None]
    tps = [None, 2408, None, 2456, None, 2626, 2726, 2790, 2920, 3103]
    epsq = {5: 7.52, 8: 10.63, 9: 11.44}
    labels = {7: 'Interest on advances', 17: 'Loan processing & other asset fees', 19: 'Credit card income', 20: 'Treasury income',
              21: 'General banking, cross-sell & deposit fees', 22: 'Transaction banking, forex & misc.'}
    for r, t in labels.items(): label(Q, f'A{r}', t)
    def qset(col, row, val, fmt=None):
        c = Q.Range(f'{col}{row}')
        if val is None: return
        c.Value = val
        if fmt: c.NumberFormat = fmt
    skip = {16, 44, 46, 47, 48, 179, 199, 207, 212, 228}
    for i, c in enumerate(QC):
        for r, f in qpat.items():
            Q.Range(f'{c}{r}').FormulaR1C1 = f
        for r, v in zip((7, 8, 9, 10), interest[i]): qset(c, r, v * 10)
        Q.Range(f'{c}6').Formula = f'=SUM({c}7:{c}10)'
        ie, oi, es, ox, pr, tx, pat = pnl[i]
        qset(c, 11, ie * 10)
        for r in (12, 13, 14): Q.Range(f'{c}{r}').ClearContents()
        for r, v in zip((17, 21, 19, 22, 20), oinc[i]): qset(c, r, v * 10, '#,##0')
        Q.Range(f'{c}16').Formula = f'={c}17+{c}19+{c}20+{c}21+{c}22'
        qset(c, 26, es * 10); qset(c, 27, ox * 10); qset(c, 33, pr * 10); qset(c, 42, tx * 10)
        Q.Range(f'{c}44').Formula = f'={c}41-{c}42'
        shf, dep, bor, oli, cash, inv, adv, fa, oa = bsq[i]
        capm = capital[i] / 10
        qset(c, 50, capm); qset(c, 52, shf * 10 - capm); qset(c, 53, dep * 10); qset(c, 54, bor * 10); qset(c, 55, oli * 10)
        qset(c, 58, cash * 10); qset(c, 60, inv * 10); qset(c, 61, adv * 10); qset(c, 62, fa * 10); qset(c, 63, oa * 10)
        Q.Range(f'{c}59').ClearContents(); Q.Range(f'{c}51').ClearContents()
        ga, cof, nim = rep[i]
        qset(c, 77, ga / 100, '0.00%'); qset(c, 81, cof / 100, '0.00%'); qset(c, 83, nim / 100, '0.00%')
        Q.Range(f'{c}73').Formula = f'=+{c}83'
        if i in epsq: qset(c, 46, epsq[i], '0.00')
        pc = chr(ord(c) - 1) if c != 'O' else 'N'
        Q.Range(f'{c}47').Formula = f'={c}44*4/AVERAGE({pc}64,{c}64)'; Q.Range(f'{c}47').NumberFormat = '0.00%'
        Q.Range(f'{c}48').Formula = f'={c}44*4/AVERAGE({pc}56-{pc}53-{pc}54-{pc}55,{c}56-{c}53-{c}54-{c}55)'; Q.Range(f'{c}48').NumberFormat = '0.0%'
        op, ad, red, wo, g, n, gp, np_, pcri = npa[i]
        qset(c, 199, op * 10); qset(c, 200, ad * 10)
        qset(c, 203, (red - (wo or 0)) * 10); qset(c, 205, None if wo is None else wo * 10)
        for r in (204, 206): Q.Range(f'{c}{r}').ClearContents()
        Q.Range(f'{c}201').Formula = f'={c}203+{c}204+{c}205'
        Q.Range(f'{c}207').Formula = f'={c}199+{c}200-{c}201-{c}206'
        qset(c, 179, g * 10); qset(c, 180, gp / 100, '0.00%'); qset(c, 181, n * 10); qset(c, 182, np_ / 100, '0.00%')
        Q.Range(f'{c}183').Formula = f'={c}179*{c}184'
        Q.Range(f'{c}184').Formula = f'=({c}179-{c}181)/{c}179'
        qset(c, 185, pcri / 100, '0%')
        Q.Range(f'{c}186').Formula = f'=+{c}200*4/{pc}61'
        Q.Range(f'{c}187').Formula = f'=+({c}200-{c}203-{c}204)*4/{pc}61'
        for r in (186, 187): Q.Range(f'{c}{r}').NumberFormat = '0.00%'
        t = casa[i]
        qset(c, 141, None if t[0] is None else t[0] * 10); qset(c, 142, None if t[1] is None else t[1] * 10)
        if len(t) == 3: qset(c, 143, t[2] * 10)
        else: Q.Range(f'{c}143').Formula = f'=+{c}141+{c}142'
        for r in range(150, 176): Q.Range(f'{c}{r}').ClearContents()
        Q.Range(f'{c}162').Formula = f'=+{c}60'
        qset(c, 211, tps[i], '#,##0'); qset(c, 219, emps[i], '#,##0')
        cr_, t1_ = crar[i]
        if cr_: qset(c, 226, cr_ / 100, '0.00%')
        if t1_:
            qset(c, 227, t1_ / 100, '0.00%'); Q.Range(f'{c}228').Formula = f'={c}226-{c}227'; Q.Range(f'{c}228').NumberFormat = '0.00%'
        if emps[i]:
            Q.Range(f'{c}221').Formula = f'=({c}61+{c}53)/{c}219'; Q.Range(f'{c}221').NumberFormat = '0.00'
        else: Q.Range(f'{c}221').ClearContents()
        if tps[i]:
            Q.Range(f'{c}222').Formula = f'=({c}61+{c}53)/{c}211'; Q.Range(f'{c}222').NumberFormat = '0.00'
        else: Q.Range(f'{c}222').ClearContents()
        Q.Range(f'{c}212').ClearContents()
        for r in (36, 37, 38, 39, 40): Q.Range(f'{c}{r}').ClearContents()
    for p, c in zip(QC, QC[1:]):
        if tps[QC.index(c)] and tps[QC.index(p)]: Q.Range(f'{c}212').Formula = f'=+{c}211-{p}211'
    # year-end points Q4FY20..Q4FY24 (cols J..N) link to annual tabs
    for q, a in zip(YC, ['E', 'F', 'G', 'H', 'I']):
        f = {50: f'=BS!{a}6', 51: f'=BS!{a}11', 52: f'=BS!{a}12', 53: f'=BS!{a}28', 54: f'=BS!{a}40', 55: f'=BS!{a}50',
             56: f'=SUM({q}50:{q}55)', 58: f'=BS!{a}70+BS!{a}72', 59: f'=BS!{a}74', 60: f'=BS!{a}76', 61: f'=BS!{a}101',
             62: f'=BS!{a}114', 63: f'=BS!{a}124', 64: f'=SUM({q}58:{q}63)', 86: f'=+{q}61', 116: f'=+{q}86/{q}140', 117: f'=+{q}61/{q}53',
             137: f'=+{q}64', 139: f'=+{q}54', 140: f'=+{q}53', 141: f'=BS!{a}30', 142: f'=BS!{a}32', 143: f'=+{q}141+{q}142',
             144: f'=+{q}143/{q}140', 150: f'=BS!{a}77', 151: f'=+{q}150/{q}162', 152: f'=+{q}150/{q}140', 154: f'=BS!{a}76-BS!{a}77',
             162: f'={q}150+{q}154', 179: f"='Asset Quality'!{a}19", 180: f"='Asset Quality'!{a}20", 181: f"='Asset Quality'!{a}27",
             182: f"='Asset Quality'!{a}28", 183: f'={q}179*{q}184', 184: f'=({q}179-{q}181)/{q}179',
             211: f'=Operational!{a}6', 219: f'=Operational!{a}12', 221: f'=({q}61+{q}53)/{q}219', 222: f'=({q}61+{q}53)/{q}211',
             226: f"='Capital Analysis'!{a}6", 227: f"='Capital Analysis'!{a}7", 228: f"='Capital Analysis'!{a}8"}
        for r, v in f.items(): Q.Range(f'{q}{r}').Formula = v
        for r in (180, 182, 226, 227, 228): Q.Range(f'{q}{r}').NumberFormat = '0.00%'
    # loan book
    seg_labels = {86: 'Global Advances (Net)', 87: 'Retail secured', 89: 'Commercial Banking', 91: 'Inclusive banking (Micro Finance)',
                  93: 'Mortgages (MBL + Home Loans)', 95: 'Credit Cards & Personal Loans', 97: '', 99: 'Vehicle Finance (Wheels)',
                  101: 'Commercial Vehicle', 102: 'Auto (cars, two-wheelers)', 103: 'Tractor', 104: 'Business & Agri banking (incl. MSME)',
                  106: 'EEFI (NBFC lending up to FY24)', 108: 'Real Estate Group & Renewable', 110: 'Gold', 112: 'Others',
                  115: 'Total Advances (gross loan portfolio)'}
    for r, t in seg_labels.items(): Q.Range(f'A{r}').Value = t if t else None
    seg = {}  # col -> {row: Rs cr}
    seg['J'] = {99: 13000, 93: 11900, 110: 50, 104: 2300, 106: 1900, 108: 800}
    seg['K'] = {99: 13012, 93: 15276, 104: 3387, 106: 1426, 108: 621, 112: 1634}
    seg['L'] = {99: 17300, 93: 19178, 104: 5511, 106: 2035, 108: 783, 112: 3024}
    seg['M'] = {99: 22882, 93: 23858, 95: 2110, 104: 9226, 106: 2551, 108: 1243, 112: 2200}
    seg['N'] = {99: 28902, 93: 28186, 95: 3924, 104: 13425, 106: 2972, 108: 1934, 112: 2832}
    old_fmt = [  # wheels,MBL,HL,gold,MFI,CC,PL,BB,agri,EEFI,REG,SME,others
        [30236, 25136, 8652, 1791, 7958, 3209, 1053, 7526, 6304, 3167, 2087, 158, 2515],
        [32153, 25823, 9120, 1986, 7644, 3295, 1035, 8280, 6688, 3731, 2326, 146, 2804],
        [34339, 26698, 9529, 1968, 7171, 2985, 926, 8939, 6902, 3879, 2643, 135, 2807],
        [36623, 28050, 10048, 1896, 6670, 2464, 826, 9562, 7301, 4145, 3212, 117, 4792]]
    for col, v in zip('OPQR', old_fmt):
        w, mbl, hl, gold, mfi, cc, pl_, bb, agri, eefi, reg, sme, oth_ = v
        seg[col] = {91: mfi, 93: mbl + hl, 95: cc + pl_, 99: w, 104: bb + agri + sme, 106: eefi, 108: reg, 110: gold, 112: oth_}
    new_fmt = {  # mortgage,auto,CC,PL/BL,CV,BB,EEFI,REG,renewable,MFI,tractor,gold,others
        'S': [38654, 16145, 2327, 725, 17652, 15638, 4100, 3396, 1368, 6506, 4308, 1980, 4827],
        'T': [39755, 16898, 2258, 649, 19085, 15908, 4107, 3754, 1677, 6458, 4651, 2347, 5331],
        'V': [42438, 18571, 2196, 753, 22336, 17641, 5713, 5011, 2603, 7150, 5456, 3941, 6518],
        'W': [43318, 19511, 2248, 896, 23427, 18727, 5777, 5233, 3052, 7488, 5681, 4547, 4343],
        'X': [44359, 20917, 2399, 1176, 24873, 19908, 6246, 5582, 3620, 7933, 5963, 4737, 6056]}
    for col, v in new_fmt.items():
        mort, auto, cc, plb, cv, bb, eefi, reg, ren, mfi, trac, gold, oth_ = v
        seg[col] = {91: mfi, 93: mort, 95: cc + plb, 101: cv, 102: auto, 103: trac, 104: bb, 106: eefi, 108: reg + ren, 110: gold, 112: oth_}
    seg['U'] = {91: 6606, 93: 41100, 95: 2835, 99: 43700, 104: 18800, 106: 4740, 108: 4200, 110: 3000, 112: 4940}
    for col, d in seg.items():
        for r in (87, 89, 91, 93, 95, 97, 99, 101, 102, 103, 104, 106, 108, 110, 112): Q.Range(f'{col}{r}').ClearContents()
        for r, v in d.items(): qset(col, r, v * 10, '#,##0')
        if 101 in d: Q.Range(f'{col}99').Formula = f'=SUM({col}101:{col}103)'
        Q.Range(f'{col}87').Formula = f'={col}93+{col}99+{col}110'
        Q.Range(f'{col}89').Formula = f'={col}104+{col}106+{col}108'
        Q.Range(f'{col}115').Formula = f'={col}91+{col}93+{col}95+{col}99+{col}104+{col}106+{col}108+{col}110+{col}112'
        for r in (87, 89, 99, 115): Q.Range(f'{col}{r}').NumberFormat = '#,##0'
        for r in (91, 93, 95, 99, 104, 106, 108, 110, 112):
            Q.Range(f'{col}{r+1}').Formula = f'=+{col}{r}/{col}115'; Q.Range(f'{col}{r+1}').NumberFormat = '0.0%'
    Q.Range('A118').Value = 'Disbursements (segment split not disclosed by AU)'
    clear(Q, 'A119:A133')
    Q.Rows('119:134').Hidden = True
    # growth columns
    Q.Range('Y5:Z239').ClearContents()
    pct = [67, 68, 69, 70, 71, 72, 73, 77, 81, 83, 144, 180, 182, 184, 186, 187, 226, 227, 228]
    amt = [6, 7, 8, 9, 10, 11, 15, 16, 17, 19, 20, 21, 22, 23, 25, 26, 27, 31, 32, 33, 41, 42, 44, 50, 52, 53, 54, 55, 56, 58, 60, 61, 62, 63, 64,
           86, 87, 89, 91, 93, 95, 99, 101, 102, 103, 104, 106, 108, 110, 112, 115, 140, 141, 142, 143, 179, 181, 200, 207, 211, 219]
    for r in amt:
        Q.Range(f'Y{r}').Formula = f'=IFERROR(X{r}/T{r}-1,"-")'; Q.Range(f'Z{r}').Formula = f'=IFERROR(X{r}/W{r}-1,"-")'
        Q.Range(f'Y{r}').NumberFormat = '0.0%'; Q.Range(f'Z{r}').NumberFormat = '0.0%'
    for r in pct:
        Q.Range(f'Y{r}').Formula = f'=IFERROR((X{r}-T{r})*10000,"-")'; Q.Range(f'Z{r}').Formula = f'=IFERROR((X{r}-W{r})*10000,"-")'
        Q.Range(f'Y{r}').NumberFormat = '0'; Q.Range(f'Z{r}').NumberFormat = '0'
    Q.Range('Y49').Value = '% yoy'; Q.Range('Z49').Value = '% qoq'
    Q.Columns('AA:DC').Hidden = True
    label(Q, 'A233', 'Note: Rs mn from presentations rounded to Rs 1 crore. Y/Z show % change, or bps for ratio rows.')
    for r in range(235, 239): Q.Range(f'A{r}').ClearContents()

    # ============================================================== Quarterly charts (last six quarters S..X)
    for c, q in zip('BCDEFG', 'STUVWX'):
        for r, f in ((1, f'=+Qtrly!{q}4'), (2, f'=+Qtrly!{q}15/1000'), (3, f'=+Qtrly!{q}83'), (27, f'=+Qtrly!{q}115/1000'), (28, f'=+Qtrly!{q}116'),
                     (52, f'=+Qtrly!{q}140/1000'), (53, f'=+Qtrly!{q}144'), (79, f'=+Qtrly!{q}186'), (103, f'=+Qtrly!{q}187'),
                     (146, f'=+Qtrly!{q}180'), (169, f'=+Qtrly!{q}182')):
            QCH.Range(f'{c}{r}').Formula = f
    clear(QCH, 'B130:G133'); clear(QCH, 'B147:G150'); clear(QCH, 'B170:G173')
    for a in ('A130', 'A147', 'A148', 'A149', 'A150', 'A170', 'A171', 'A172', 'A173'): clear(QCH, a)
    clear(QCH, 'B129:G129'); clear(QCH, 'A129')
    label(QCH, 'A27', 'Gross loan portfolio'); label(QCH, 'A28', 'CD ratio (net advances / deposits)')

    # ============================================================== Chart tab
    CHT.Range('A2:L91').ClearContents()
    qs = list('PQRSTUVWX')
    for c, q in zip('DEFGHIJKL', qs):
        for hdr in (2, 21, 39): CHT.Range(f'{c}{hdr}').Formula = f'=Qtrly!{q}4'
        for r, f in ((3, f'=Qtrly!{q}15/1000'), (4, f'=Qtrly!{q}83'), (22, f'=Qtrly!{q}115/1000'), (23, f'=Qtrly!{q}116'),
                     (40, f'=Qtrly!{q}140/1000'), (41, f'=Qtrly!{q}144')):
            CHT.Range(f'{c}{r}').Formula = f; CHT.Range(f'{c}{r}').NumberFormat = '0.0%' if r in (4, 23, 41) else '#,##0.0'
    for r, t in ((3, 'NII (Rs bn)'), (4, 'NIM (reported)'), (22, 'Gross loan portfolio (Rs bn)'), (23, 'CD ratio'), (40, 'Deposits (Rs bn)'), (41, 'CASA (%)')):
        CHT.Range(f'A{r}').Value = t
    CHT.Range('A61').Value = 'Loan mix, Q2FY27'; CHT.Range('B61').Value = '%'
    for i, r in enumerate((91, 93, 95, 99, 104, 106, 108, 110, 112)):
        CHT.Range(f'A{62+i}').Formula = f'=Qtrly!A{r}'; CHT.Range(f'B{62+i}').Formula = f'=Qtrly!X{r+1}'
        CHT.Range(f'B{62+i}').NumberFormat = '0.0%'

    # ============================================================== Valuation
    VAL.Range('B3').Value = 4; VAL.Range('E3').Value = 4; VAL.Range('B4').Value = 7; VAL.Range('E4').Value = 7
    VAL.Range('B6').Value = 1.0; VAL.Range('E6').Value = 1.0
    VAL.Range('A6').Value = 'Beta (assumed)'; VAL.Range('D6').Value = 'Beta (assumed)'
    VAL.Range('A8').Value = 'Avg. RoE (%) - FY27E-FY28E'; VAL.Range('D8').Value = 'Avg. RoE (%) - FY27E-FY28E'
    VAL.Range('B8').Formula = '=AVERAGE(Ratios!L129:M129)*100'; VAL.Range('E8').Formula = '=AVERAGE(Ratios!L128:M128)*100'
    for c in 'BE':
        VAL.Range(f'{c}10').Formula = '=BS!M26'; VAL.Range(f'{c}11').Formula = '=BS!M21+0'
        VAL.Range(f'{c}12').Formula = "='Asset Quality'!M27"; VAL.Range(f'{c}14').Formula = '=Ratios!M118'
        VAL.Range(f'{c}16').Formula = '=Ratios!J5'
        VAL.Range(f'{c}18').Formula = f'=(({c}15/{c}16)^(1/1.3)-1)*100'
    for c, t in (('A', 'A'), ('D', 'D')):
        VAL.Range(f'{c}10').Value = 'Networth FY28E (Rs mn)'; VAL.Range(f'{c}12').Value = 'Less: Net NPA FY28E (Rs mn)'
        VAL.Range(f'{c}14').Value = 'Shares O/s FY28E (mn)'; VAL.Range(f'{c}18').Value = 'Annualized (%) to Mar-2028'
    for r, t in ((20, 'Assumptions'), (21, 'Terminal growth (g) 4% and risk-free rate 7% as in the house template.'),
                 (22, 'Expected market return 12%; beta of 1.0 is an assumption, not a measured value.'),
                 (23, 'Cost of equity = risk-free rate + (12% - risk-free rate) x beta.'),
                 (24, 'Intrinsic P/ABV = (RoE - g) / (CoE - g), on average FY27E-FY28E RoE.'),
                 (25, 'The two intrinsic methods are cross-checks. They give a much lower multiple than the target multiple at right.'),
                 (26, ''), (27, ''), (28, '')):
        VAL.Range(f'A{r}').Value = t if t else None
    rows = [('G1', 'Target price used in the result note'), ('G3', 'FY28E adjusted book value per share (Rs)'), ('G5', 'Target P/ABV (x) - to be confirmed'),
            ('G7', 'Target price (Rs)'), ('G8', 'CMP (Rs), 4-Dec-2026'), ('G9', 'Upside (%)'), ('G11', 'Target price (Rs): multiple (down) / ABV change (across)')]
    for a, t in rows: VAL.Range(a).Value = t
    VAL.Range('H3').Formula = '=Ratios!M125'; VAL.Range('H5').Value = 3.0
    VAL.Range('H7').Formula = '=H3*H5'; VAL.Range('H8').Formula = '=Ratios!J5'; VAL.Range('H9').Formula = '=(H7/H8-1)*100'
    for a, f in (('H3', '0.0'), ('H5', '0.00"x"'), ('H7', '#,##0'), ('H8', '#,##0.0'), ('H9', '0.0')): VAL.Range(a).NumberFormat = f
    VAL.Range('H5').Font.Color = 0xFF0000; VAL.Range('H5').Interior.Color = 0x99FFFF
    for j, d in enumerate([-0.05, 0, 0.05]):
        c = 'HIJ'[j]; VAL.Range(f'{c}12').Value = d; VAL.Range(f'{c}12').NumberFormat = '0%'; VAL.Range(f'{c}12').Font.Bold = True
    for i, m in enumerate([2.0, 2.5, 3.0, 3.5]):
        VAL.Range(f'G{13+i}').Value = m; VAL.Range(f'G{13+i}').NumberFormat = '0.00"x"'
        for c in 'HIJ':
            VAL.Range(f'{c}{13+i}').Formula = f'=$G{13+i}*$H$3*(1+{c}$12)'; VAL.Range(f'{c}{13+i}').NumberFormat = '#,##0'
    VAL.Range('G1').Font.Bold = True; VAL.Columns('G').ColumnWidth = 50; VAL.Columns('H:J').ColumnWidth = 12

    # ============================================================== chart data tabs (annual)
    # Story in Chart: B..J = FY20..FY28E, already linked to Ratios E..M
    for ws, cols in ((STORY, 'BCDEFGHIJ'), (DEP, 'CDEFGHIJK'), (SLIP, 'CDEFGHIJK'), (SEG, 'CDEFGHIJK')):
        pass
    years = ['2020', '2021', '2022', '2023', '2024', '2025', '2026', '2027E', '2028E']
    for hdr in (1, 28, 55, 81, 108, 136, 164, 191, 218, 244):
        for c, y in zip('BCDEFGHIJ', years): STORY.Range(f'{c}{hdr}').Value = y
    STORY.Range('B245').ClearContents(); STORY.Range('B246').ClearContents()
    # Deposits tab: B = FY19 (not available), C..K = FY20..FY28E
    for hdr in (1, 29, 55, 80, 108):
        DEP.Range(f'B{hdr}').ClearContents()
        for c, y in zip('CDEFGHIJK', years): DEP.Range(f'{c}{hdr}').Value = y
    dq = ['J', 'K', 'L', 'M', 'N', 'R', 'V']
    DEP.Range('B2:B120').ClearContents()
    for i, (c, a) in enumerate(zip('CDEFGHIJK', AN)):
        DEP.Range(f'{c}2').Formula = f'=+BS!{a}28/1000'
        if i: DEP.Range(f'{c}3').Formula = f'=+{c}2/{chr(ord(c)-1)}2-1'
        else: DEP.Range(f'{c}3').ClearContents()
        DEP.Range(f'{c}30').Formula = f'=+BS!{a}34/1000'; DEP.Range(f'{c}31').Formula = f'=+BS!{a}35'
        DEP.Range(f'{c}56').Formula = f'=+BS!{a}103'
        DEP.Range(f'{c}81').Formula = f'=+Yields!{a}9'; DEP.Range(f'{c}82').Formula = f'=+Yields!{a}12'
        DEP.Range(f'{c}109').Formula = f'=+Yields!{a}14'
    # slippage tab
    for hdr in (1, 27, 53, 81, 102, 120, 124):
        SLIP.Range(f'B{hdr}').ClearContents()
        n = 9 if hdr in (1, 27, 53) else 7
        for c, y in zip('CDEFGHIJK'[:n], years[:n]): SLIP.Range(f'{c}{hdr}').Value = y
    SLIP.Range('B2:B125').ClearContents()
    for i, (c, a) in enumerate(zip('CDEFGHIJK', AN)):
        if i:
            SLIP.Range(f'{c}2').Formula = f"=+'Asset Quality'!{a}8"; SLIP.Range(f'{c}28').Formula = f"=+'Asset Quality'!{a}22"
        else:
            SLIP.Range(f'{c}2').ClearContents(); SLIP.Range(f'{c}28').ClearContents()
        if i < 7:
            SLIP.Range(f'{c}82').Formula = f'=+Qtrly!{dq[i]}180'; SLIP.Range(f'{c}121').Formula = f'=+Qtrly!{dq[i]}182'
    for a in ('A54', 'A83', 'A103', 'A122', 'A125'): clear(SLIP, a)
    # segment tab: B..H -> hide FY19, C..I = FY20..FY26
    for hdr in (1, 59):
        SEG.Range(f'B{hdr}:K{hdr}').ClearContents()
        for c, y in zip('CDEFGHI', years[:7]): SEG.Range(f'{c}{hdr}').Value = y
    SEG.Range('B2:K28').ClearContents(); SEG.Range('B60:K67').ClearContents()
    groups = [(5, 91, 'Inclusive banking (MFI)'), (8, 93, 'Mortgages (MBL + HL)'), (11, 95, 'Cards & Personal Loans'), (14, 104, 'Business & Agri banking'),
              (17, 99, 'Vehicle Finance'), (20, 106, 'EEFI / NBFC lending'), (23, 108, 'Real Estate & Renewable'), (26, None, 'Gold & others')]
    for i, (c, q) in enumerate(zip('CDEFGHI', dq)):
        prev = chr(ord(c) - 1)
        SEG.Range(f'{c}2').Formula = f'=+Qtrly!{q}115/1000'
        if i: SEG.Range(f'{c}3').Formula = f'=+{c}2/{prev}2-1'
        for k, (r, qr, nm) in enumerate(groups):
            f = f'=+Qtrly!{q}{qr}/1000' if qr else f'=+(Qtrly!{q}110+Qtrly!{q}112)/1000'
            SEG.Range(f'{c}{r}').Formula = f
            if i: SEG.Range(f'{c}{r+1}').Formula = f'=IFERROR(+{c}{r}/{prev}{r}-1,"")'
            SEG.Range(f'{c}{r+2}').Formula = f'=+{c}{r}/{c}$2'
            SEG.Range(f'{c}{60+k}').Formula = f'=+{c}{r+2}'
            for rr, fm in ((r, '#,##0.0'), (r + 1, '0.0%'), (r + 2, '0.0%'), (60 + k, '0.0%')): SEG.Range(f'{c}{rr}').NumberFormat = fm
    for k, (r, qr, nm) in enumerate(groups):
        SEG.Range(f'A{r}').Value = nm; SEG.Range(f'A{60+k}').Value = nm
    SEG.Columns('B').Hidden = True
    SEG.Range('A2').Value = 'Gross loan portfolio'

    # ============================================================== Sheet1 (ESOP note)
    SH1.Range('A1:H20').ClearContents()
    SH1.Range('A2').Value = 'Employee stock options'
    SH1.Range('A3').Value = 'ESOP outstanding (reserve), Rs mn, as shown in the balance sheet. Option-count detail not compiled.'
    for c, a, y in zip('BCDEFGH', H, ['FY20', 'FY21', 'FY22', 'FY23', 'FY24', 'FY25', 'FY26']):
        SH1.Range(f'{c}7').Value = y; SH1.Range(f'{c}8').Formula = f'=BS!{a}11'; SH1.Range(f'{c}8').NumberFormat = '#,##0'
    SH1.Range('A8').Value = 'ESOP outstanding'

    # ============================================================== Fund valuation sheet
    FUND.Range('E8').Value = NAME
    for a in ('B8', 'C8', 'D8', 'F8', 'G8', 'H8', 'I8', 'J8', 'L8', 'M8', 'N8'):
        if not FUND.Range(a).HasFormula: FUND.Range(a).ClearContents()
    FUND.Range('F8').Value = 'Private Bank'
    FUND.Range('K8').Formula = '=Ratios!J6'; FUND.Range('O8').Formula = '=Ratios!J5'; FUND.Range('P8').Formula = '=Ratios!J5*Ratios!M118/10'

    # ============================================================== Guidance map
    GM.Range('A1:F40').ClearContents()
    GM.Range('A1').Value = f'{NAME} - Q2FY27 guidance map (concall 24-Oct-2026)'
    heads = ['Parameter', 'Management guidance (Q2FY27 call, 24-Oct-2026)', 'Model driver (cell)', 'FY27E', 'FY28E', 'How applied / comment']
    for j, t in enumerate(heads): GM.Cells(3, j + 1).Value = t
    G = [
        ('Loan growth', 'Target about 25% YoY; 2-2.5x nominal GDP; depends on conditions', 'BS!L102 / M102', 'BS!{c}102', '0.0%', 'Q2FY27 GLP +25% YoY, net advances +28%.'),
        ('Deposit growth', 'Faster than or in line with loan growth', 'BS!L29 / M29', 'BS!{c}29', '0.0%', 'Q2FY27 deposits +29% YoY; kept slightly above loan growth.'),
        ('CASA ratio', 'No number given', 'BS!L35 / M35', 'BS!{c}35', '0.0%', 'Q2FY27 29.5% (partly transactional current-account flows).'),
        ('Credit-deposit ratio', 'No number given', 'BS row 103', 'BS!{c}103', '0.0%', 'Reported CD ex-refinance 80%.'),
        ('Yield on advances', '30% floating book reprices over 3-4 months after the 25 bp repo hike; 70% fixed', 'Yields!L7 / M7', 'Yields!{c}7', '0.00%', 'Model yield is on average NET advances, not the reported gross-advance yield (13.6% in Q2).'),
        ('Cost of deposits', 'Depends on liquidity and competition; rates have started to rise', 'Yields!L11 / M11', 'Yields!{c}11', '0.00%', 'Small increase in FY28E.'),
        ('NIM', 'No number given; loan spreads stable in Q2', 'Yields row 14 (output)', 'Yields!{c}14', '0.00%', 'Model basis differs from reported NIM (5.8% in H1FY27).'),
        ('Net interest income growth', 'Not guided', 'PL row 28 (output)', 'PL!{c}28', '0.0%', 'H1FY27 +32% YoY.'),
        ('Cost to assets', 'To improve YoY on a full-year basis', 'PL row 47 (output)', 'PL!{c}47', '0.00%', 'Staff and other opex growth are inputs on PL rows 49 and 54.'),
        ('Cost to income', 'Not guided', 'PL row 46 (output)', 'PL!{c}46', '0.0%', ''),
        ('Credit cost (% of avg total assets)', 'Close to 90 bps for FY27; H1 73-74 bps (81 incl. CGFMU premium); 90-100 bps through the cycle', 'PL!L74 / M74; Ratios row 83', 'Ratios!{c}83', '0.00%', 'Driver is provisions % of avg net advances (PL row 74); CGFMU premium sits in opex.'),
        ('Gross NPA', 'No number given', 'Asset Quality rows 8, 12, 14, 16', "'Asset Quality'!{c}20", '0.00%', 'Q2FY27 1.99%.'),
        ('Net NPA', 'PCR is not targeted', 'Asset Quality!L39 / M39', "'Asset Quality'!{c}28", '0.00%', 'PCR assumed 60% / 62%.'),
        ('Return on assets', 'No fresh figure on the Q2 call (~1.8% was cited in a question); levers: cost efficiency, funding-cost gap, fee pools', 'Ratios row 127 (output)', 'Ratios!{c}127', '0.00%', 'H1FY27 RoA was 1.7%; model leaves room for rate and insurance-commission risk.'),
        ('Return on equity', 'Not guided', 'Ratios row 128 (output)', 'Ratios!{c}128', '0.0%', ''),
        ('PAT (Rs mn)', 'Not guided', 'PL row 93 (output)', 'PL!{c}93', '#,##0', ''),
        ('PAT growth', 'Not guided', 'PL row 94 (output)', 'PL!{c}94', '0.0%', 'H1FY27 +45% YoY.'),
        ('Tier I ratio', 'Shareholder enabling resolution up to Rs 7,500 crore equity (AGM notice, July 2026)', 'Capital Analysis!L11', "'Capital Analysis'!{c}7", '0.00%', 'Raise NOT modelled. It would lift book value and CRAR and lower RoE.'),
        ('Capital adequacy (CRAR)', 'See above', 'Capital Analysis rows 12 and 18', "'Capital Analysis'!{c}6", '0.00%', 'Tier II Rs 21bn / 23bn; RWA 60% of assets.'),
        ('Tax rate', 'Not guided', 'PL!L90 / M90', 'PL!{c}90', '0.0%', 'H1FY27 25.5%.'),
        ('Insurance commission consultation', 'Possible 7-8 bps RoA effect if finalised as proposed', 'Not modelled separately', None, None, 'FY28E commission growth moderated to 19%.'),
        ('Universal Bank licence', 'In-principle approval Aug-2025; final application filed Mar-2026', 'Not modelled', None, None, 'No change to RWA or priority-sector assumptions.'),
    ]
    for i, (a, b, cell, ref, fmt, com) in enumerate(G):
        r = 4 + i
        GM.Range(f'A{r}').Value = a; GM.Range(f'B{r}').Value = b; GM.Range(f'C{r}').Value = cell; GM.Range(f'F{r}').Value = com
        if ref:
            GM.Range(f'D{r}').Formula = '=' + ref.format(c='L'); GM.Range(f'E{r}').Formula = '=' + ref.format(c='M')
            GM.Range(f'D{r}:E{r}').NumberFormat = fmt
        else:
            GM.Range(f'D{r}').Value = 'n.a.'; GM.Range(f'E{r}').Value = 'n.a.'
    GM.Range('A27').Value = 'Rs mn unless stated. FY27E / FY28E columns are live links to the model; FY28E values are house assumptions, not guidance.'
    GM.Range('A4:F25').WrapText = True; GM.Range('A4:F25').VerticalAlignment = -4160
    GM.Rows('4:25').AutoFit()

    # ============================================================== Notes tab
    nt = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count)); nt.Name = 'Notes'
    notes = [
        'Standalone (the bank has no subsidiaries), Rs mn. Layout follows the house small finance bank model; column E = FY20, K = FY26, L-M = FY27E-FY28E.',
        'Annual actuals FY20-FY26: annual reports FY21-FY26. FY20 is the comparative column of the FY21 report. Columns FY17-FY19 are hidden and empty.',
        'Quarterly (Q1FY25-Q2FY27): quarterly results and investor presentations, rounded to Rs 1 crore. Columns J-N of the Qtrly tab are March year-end points linked to the annual tabs.',
        'Fincare Small Finance Bank merged with effect from 1-Apr-2024, so FY25 onward is not like-for-like with FY24 and earlier.',
        'FY21 other income includes large investment sale gains, so FY21 profit is not a run-rate.',
        'FY23 had a 1:1 bonus; FY20-FY22 per-share data are adjusted by a factor of 2. EPS for actuals is reported basic.',
        'FY20 averages use closing balances (no FY19 column), so FY20 yields, RoA and RoE are on a different basis.',
        'Net NPA for FY22-FY26 is after the Rs 41 crore floating provision. NPA provision movement for FY21-FY26 is derived from gross less net NPA and write-offs.',
        'Assumed, not disclosed: savings deposit rate 5.0% (Resource Costs), beta 1.0 (Valuation), CRR and SLR ratios on the Borrowings tab (template values).',
        'Left blank because not compiled or not disclosed: disbursements by segment, investment split by quarter, instrument-wise Tier II debt, geography and industry exposure, restructured-book trend.',
        'Loan segment groupings changed in FY26 presentations; earlier years are regrouped on a best-fit basis (FY20-FY23 segments partly shown under others).',
        'Forecast balancing item is balances with RBI (BS row 72). Check rows: BS row 132 and Ratios row 144 should be zero.',
        'Not modelled: equity raise (Rs 7,500 crore enabling approval), insurance commission rules, Universal Bank transition, off-book portfolio.',
        'The target multiple (Valuation!H5) is a judgement still to be confirmed. The RoE-CoE intrinsic methods on the same tab give a much lower multiple.',
        'The FY20 loan segment total (Rs 29,950 crore) adds only the segments that could be identified, so FY20 gross loans are likely understated and FY21 growth overstated.',
        'Classification: treated as a private sector (universal) bank from 4-Dec-2026. History to date was reported under small finance bank rules; forecasts do not yet include any effect of the change (priority-sector, risk weights, capital).',
    ]
    nt.Range('A1').Value = f'{NAME} - sources, basis and caveats'; nt.Range('A1').Font.Bold = True; nt.Range('A1').Font.Size = 13
    for i, t in enumerate(notes):
        nt.Range(f'A{3+i}').Value = f'{i+1}. {t}'
    nt.Columns('A').ColumnWidth = 140; nt.Range('A3:A20').WrapText = True; nt.Range('A3:A20').VerticalAlignment = -4160
    xl.ActiveWindow.DisplayGridlines = False

    # ============================================================== presentation fixes
    for ws in (RA, PL, BS, AQ, ADV, AVG, RC, YL, CAP, OPS):
        hdrs = [4, 8, 21, 39, 52, 70, 87, 96, 109, 116, 132] if ws.Name == 'Ratios' else [4]
        for h in hdrs:
            for c in H: ws.Range(f'{c}{h}').NumberFormat = '0'
    for c, y in zip('IJKLMNOPQ', [2020, 2021, 2022, 2023, 2024, 2025, 2026, '2027E', '2028E']):
        BOR.Range(f'{c}4').NumberFormat = '@' if isinstance(y, str) else '0'; BOR.Range(f'{c}4').Value = y
        for h in (4, 15):
            SUB.Range(f'{c}{h}').NumberFormat = '@'
            SUB.Range(f'{c}{h}').Value = y if isinstance(y, str) else f'FY{str(y)[2:]}'
        if isinstance(y, str): SUB.Range(f'{c}4').Value = SUB.Range(f'{c}15').Value = 'FY' + y[2:]
    SUB.Columns('A').ColumnWidth = 40; SUB.Range('B5').ClearContents(); SUB.Range('A6').Value = 'Instrument-wise detail not compiled.'
    for a in ('F35:H35', 'E73:K73', 'E75:K84'): clear(PL, a)
    for a in ('L43:M49', 'L88:M100', 'L105:M113', 'L115:M121'): clear(BS, a)
    for c in FC:
        for r in (11, 12, 26): BS.Range(f'{c}{r}').NumberFormat = '#,##0'
    BS.Range('N4').Value = 'Q2FY27'
    clear(ADV, 'L12:M31')
    label(AQ, 'A12', '% of opening GNPAs (fcst: of opening + additions)')
    label(AQ, 'A22', 'Net slippage ex write-offs / opening net advances')
    for c in AN: AQ.Range(f'{c}50').NumberFormat = '0.0%'
    for c in 'NOR':
        for r in (7, 9, 15, 19, 33): AQ.Range(f'{c}{r}').NumberFormat = '#,##0'
    for r in range(6, 229):
        fmt = Q.Range(f'X{r}').NumberFormat
        Q.Range(f'O{r}:W{r}').NumberFormat = fmt
    # empty template blocks on the slippage tab
    for a in ('53:80', '102:119', '123:125'): SLIP.Rows(a).Hidden = True
    for c in 'CDEFGHI':
        SEG.Range(f'{c}3').NumberFormat = '0.0%'
    RA.Range('A165:T169').ClearFormats()
    CHT.Columns('A').ColumnWidth = 40
    VAL.Columns('B').ColumnWidth = 13; VAL.Columns('E').ColumnWidth = 13
    for ws in wb.Worksheets:
        for i in range(1, ws.ChartObjects().Count + 1):
            ch = ws.ChartObjects(i).Chart
            if ch.HasTitle:
                t = ch.ChartTitle.Text
                if 'ESFB' in t or 'Equitas' in t: ch.ChartTitle.Text = 'AU CAGR (FY26-28E)'
                elif t.strip() == '%' and ws.Name == 'Chart': ch.ChartTitle.Text = 'Loan mix, Q2FY27'
                print('chart title:', ws.Name, repr(ch.ChartTitle.Text))
            for ax in (1, 2):
                try:
                    a = ch.Axes(ax)
                    if a.HasTitle: print('axis title:', ws.Name, repr(a.AxisTitle.Text))
                except Exception: pass
    nt.Move(None, wb.Worksheets(wb.Worksheets.Count))

    # ============================================================== hide empty years, break links, calculate
    for ws in (RA, PL, BS, AQ, ADV, AVG, RC, YL, CAP, OPS):
        ws.Columns('B:D').Hidden = True
        ws.Range('L4').Value = '2027E' if ws.Name not in ('Ratios',) else ws.Range('L4').Value
        ws.Range('M4').Value = '2028E' if ws.Name not in ('Ratios',) else ws.Range('M4').Value
    RA.Range('L4').Value = '2027E'; RA.Range('M4').Value = '2028E'
    links = wb.LinkSources(1)
    if links:
        for l in links:
            try: wb.BreakLink(l, 1)
            except Exception as e: print('link', e)
    xl.Calculation = -4105
    xl.CalculateFull()
    # number formats on cells left unformatted by the template
    def tidy(ws, first_row, cols=None):
        u = ws.UsedRange
        for r in range(first_row, u.Row + u.Rows.Count):
            for k in range(2, u.Column + u.Columns.Count):
                c = ws.Cells(r, k)
                v = c.Value
                if not isinstance(v, float) or c.EntireColumn.Hidden: continue
                if c.NumberFormat != 'General' and not (cols and abs(v) >= 100): continue
                if abs(v) >= 100: c.NumberFormat = '#,##0'
                elif v != 0 and abs(v) < 1: c.NumberFormat = '0.0%'
    tidy(AQ, 51)
    for nm, rows in (('PL', range(5, 101)), ('Resource Costs', range(5, 30))):
        ws = wb.Worksheets(nm)
        for r in rows:
            for k in (12, 13):
                c = ws.Cells(r, k); v = c.Value
                if isinstance(v, float) and abs(v) >= 100:
                    c.NumberFormat = ws.Cells(r, 10).NumberFormat if ws.Cells(r, 10).NumberFormat != 'General' else '#,##0'
                    c.Font.Size = ws.Cells(r, 10).Font.Size; c.Font.Name = ws.Cells(r, 10).Font.Name
        if nm == 'Resource Costs':
            for r in rows:
                v = ws.Cells(r, 11).Value
                if isinstance(v, float) and abs(v) >= 100:
                    ws.Cells(r, 11).NumberFormat = '#,##0'; ws.Cells(r, 11).Font.Size = ws.Cells(r, 10).Font.Size
    for r in range(5, 101):
        c = PL.Cells(r, 18); v = c.Value
        if isinstance(v, float) and abs(v) >= 100: c.NumberFormat = '#,##0'
    sh = wb.Worksheets('Sheet1'); sh.Range('F7').Copy(); sh.Range('G7:H7').PasteSpecial(-4122); xl.CutCopyMode = False
    # growth / ratio cells that have no prior year show errors: blank them
    for ws in (RA, PL, BS, AQ, ADV, AVG, RC, YL, CAP, OPS):
        used = ws.UsedRange
        last = used.Row + used.Rows.Count - 1
        vals = ws.Range(f'E1:E{last}').Value
        for r, (v,) in enumerate(vals, 1):
            if isinstance(v, int) and v < -2146820000 and ws.Range(f'E{r}').HasFormula: ws.Range(f'E{r}').ClearContents()
    xl.CalculateFull()
    for ws in wb.Worksheets:
        try:
            ws.Activate(); xl.ActiveWindow.ScrollColumn = 1; xl.ActiveWindow.ScrollRow = 1
        except Exception: pass
    RA.Activate()
    wb.SaveAs(OUT, FileFormat=51)
    wb.Close(False)
    print('saved', OUT)
finally:
    try: xl.Quit()
    except Exception: pass
