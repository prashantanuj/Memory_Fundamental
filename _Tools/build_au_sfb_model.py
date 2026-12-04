import re, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL

OUT = sys.argv[1]
YEARS = ['FY20', 'FY21', 'FY22', 'FY23', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E']
ACOL = [CL(i) for i in range(2, 11)]          # B..J
HIST, FC = ACOL[:7], ACOL[7:]                 # B..H actual, I..J forecast
QTRS = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27', 'Q2FY27']
QCOL = [CL(i) for i in range(2, 8)]           # B..G

BLUE = Font(color='0000FF'); BLK = Font(color='000000'); BOLD = Font(bold=True)
HFILL = PatternFill('solid', fgColor='1F4E78'); HFONT = Font(bold=True, color='FFFFFF')
SFILL = PatternFill('solid', fgColor='DDEBF7'); AFILL = PatternFill('solid', fgColor='FFF2CC')
TOP = Border(top=Side(style='thin'))
FMT = {'n': '#,##0;(#,##0);-', 'n1': '#,##0.0;(#,##0.0);-', 'p': '0.0%;(0.0%);-', 'p2': '0.00%;(0.00%);-',
       'x': '0.00"x"', 'r': '#,##0.00;(#,##0.00);-'}

SHEETS = {}    # name -> dict(cols, headers, rows)

def sheet(name, title, cols, headers):
    SHEETS[name] = dict(title=title, cols=cols, headers=headers, rows=[])

def S(name, label):                              # section row
    SHEETS[name]['rows'].append(dict(kind='sec', label=label))

def R(name, key, label, hist=None, f=None, fh=None, fmt='n', bold=False, scale=1.0, first=True):
    """hist: input values for actual cols; fh: formula for actual cols; f: formula for forecast cols.
    first=False: formula needs a previous column, so leave the first column blank."""
    SHEETS[name]['rows'].append(dict(kind='row', key=key, label=label, hist=hist, f=f, fh=fh,
                                     fmt=fmt, bold=bold, scale=scale, first=first))

def K(v):  # Rs '000 -> Rs Mn
    return [None if x is None else x / 1000 for x in v]

def C(v):  # Rs crore -> Rs Mn
    return [None if x is None else x * 10 for x in v]

hdr = [y if y.endswith('E') else y + 'A' for y in YEARS]

# ------------------------------------------------------------------ Ratios
sheet('Ratios', 'Key ratios and per-share data (Rs Mn unless stated)', ACOL, hdr)
# ------------------------------------------------------------------ PL
n = 'PL'; sheet(n, 'Profit & Loss account (Rs Mn)', ACOL, hdr)
R(n, 'int_adv', 'Interest on advances', K([34148376, 39473625, 48815523, 68470183, 84421476, 133683471, 157111093]), f='[YC.y_adv]*[YC.avg_adv]')
R(n, 'int_inv', 'Income on investments', K([6134691, 7730430, 7805320, 11898843, 16323875, 22381760, 26472074]), f='[YC.y_inv]*[YC.avg_inv]')
R(n, 'int_rbi', 'Interest on RBI / inter-bank balances', K([258040, 850066, 870812, 582772, 668798, 691482, 925533]), f='[YC.y_oth]*[YC.avg_dep]')
R(n, 'int_oth', 'Other interest income', K([2317736, 1446394, 1725652, 1102285, 4132982, 3880596, 1854690]), f='[YC.y_oth2]*[YC.avg_dep]')
R(n, 'int_earned', 'Interest earned', fh='SUM([int_adv]:[int_oth])', f='SUM([int_adv]:[int_oth])', bold=True)
R(n, 'x_dep', 'Interest on deposits', K([16054668, 18572104, 22635367, 33389423, 49322083, 72187221, 85573143]), f='[YC.c_dep]*[YC.avg_dep]')
R(n, 'x_rbi', 'Interest on RBI / inter-bank borrowings', K([812950, 495916, 109913, 126107, 154395, 370712, 511218]), f='[YC.c_bor]*[YC.avg_bor]*0.05')
R(n, 'x_oth', 'Other interest (refinance, Tier II, others)', K([6901822, 6778077, 4130778, 4285734, 4499815, 7963561, 9152201]), f='[YC.c_bor]*[YC.avg_bor]*0.95')
R(n, 'int_exp', 'Interest expended', fh='SUM([x_dep]:[x_oth])', f='SUM([x_dep]:[x_oth])', bold=True)
R(n, 'nii', 'Net interest income', fh='[int_earned]-[int_exp]', f='[int_earned]-[int_exp]', bold=True)
R(n, 'nii_g', '  growth', fh='[nii]/[nii@p]-1', f='[nii]/[nii@p]-1', fmt='p', first=False)
S(n, 'Other income')
R(n, 'ceb', 'Commission, exchange & brokerage', K([4291437, 4282869, 6126405, 9851003, 16225396, 22219412, 24977519]), f='[ceb@p]*(1+[ceb_g])')
R(n, 'ceb_g', '  growth', fh='[ceb]/[ceb@p]-1', f=['0.20', '0.19'], fmt='p', first=False)
R(n, 'treas', 'Profit on sale / revaluation of investments', K([1725732, 8542009, 1429695, -442789, 517489, 2351902, 3886938]), f=['700', '1000'])
R(n, 'forex', 'Exchange & derivative profit', K([0, 0, 0, 0, 893, 363802, 700890]), f=['[forex@p]*1.35', '[forex@p]*1.25'])
R(n, 'fa_sale', 'Profit on sale of fixed assets', K([-11114, -9304, -6366, -6631, -13957, -36075, -63538]), f=['-50', '-50'])
R(n, 'misc', 'Miscellaneous income (incl. PSLC, recoveries)', K([1054865, 1393752, 2387208, 943059, 729107, 364070, 277577]), f=['700', '800'])
R(n, 'oi', 'Other income', fh='[ceb]+[treas]+[forex]+[fa_sale]+[misc]', f='[ceb]+[treas]+[forex]+[fa_sale]+[misc]', bold=True)
R(n, 'tot_inc', 'Net total income', fh='[nii]+[oi]', f='[nii]+[oi]', bold=True)
S(n, 'Operating expenses')
R(n, 'staff', 'Employee cost', K([7596184, 9801731, 13789217, 17930283, 21036806, 31477604, 38481619]), f='[staff@p]*(1+[staff_g])')
R(n, 'staff_g', '  growth', fh='[staff]/[staff@p]-1', f=['0.17', '0.18'], fmt='p', first=False)
R(n, 'deprn', 'Depreciation', K([886177, 1043685, 1401666, 1854177, 2254439, 2585137, 2715072]), f=['[deprn@p]*1.20', '[deprn@p]*1.20'])
R(n, 'oth_ox', 'Other operating expenses', K([x - y - z for x, y, z in zip(
    [14178585, 16584252, 24127743, 34402699, 44648036, 59572153, 70018615],
    [7596184, 9801731, 13789217, 17930283, 21036806, 31477604, 38481619],
    [886177, 1043685, 1401666, 1854177, 2254439, 2585137, 2715072])]), f='[oth_ox@p]*(1+[oox_g])')
R(n, 'oox_g', '  growth', fh='[oth_ox]/[oth_ox@p]-1', f=['0.30', '0.22'], fmt='p', first=False)
R(n, 'opex', 'Operating expenses', fh='[staff]+[deprn]+[oth_ox]', f='[staff]+[deprn]+[oth_ox]', bold=True)
R(n, 'ppop', 'Pre-provision operating profit', fh='[tot_inc]-[opex]', f='[tot_inc]-[opex]', bold=True)
R(n, 'ppop_g', '  growth', fh='[ppop]/[ppop@p]-1', f='[ppop]/[ppop@p]-1', fmt='p', first=False)
R(n, 'prov', 'Provisions & contingencies (ex-tax)', K([2831986, 6694410, 3609743, 1548394, 4387439, 17926232, 16147143]), f='[prov_pct]*[YC.avg_adv]')
R(n, 'prov_pct', '  as % of average net advances', fh='[prov]/[YC.avg_adv]', f=['0.0108', '0.0112'], fmt='p2', first=False)
R(n, 'pbt', 'Profit before tax', fh='[ppop]-[prov]', f='[ppop]-[prov]', bold=True)
R(n, 'tax', 'Tax', K([2391907, 2878236, 3242362, 4367115, 4647101, 6821275, 8327913]), f='[pbt]*[tax_rate]')
R(n, 'tax_rate', '  effective tax rate', fh='[tax]/[pbt]', f=['0.255', '0.255'], fmt='p')
R(n, 'pat', 'Net profit', fh='[pbt]-[tax]', f='[pbt]-[tax]', bold=True)
R(n, 'pat_g', '  growth', fh='[pat]/[pat@p]-1', f='[pat]/[pat@p]-1', fmt='p', first=False)
R(n, 'pat_rep', 'Memo: reported net profit', K([6747845, 11706846, 11298342, 14279253, 15347190, 21059266, 26412543]))
R(n, 'chk', 'Check: computed less reported (should be 0)', fh='ROUND([pat]-[pat_rep],1)', fmt='n1')

# ------------------------------------------------------------------ BS
n = 'BS'; sheet(n, 'Balance sheet (Rs Mn, as at 31 March)', ACOL, hdr)
S(n, 'Capital & liabilities')
R(n, 'cap', 'Share capital', K([3041233, 3122134, 3149000, 6667450, 6691625, 7445305, 7482671]), f=['7525', '7555'])
R(n, 'esop', 'ESOP outstanding', K([521240, 1031171, 413316, 440252, 627256, 1242350, 2407582]), f=['[esop@p]+700', '[esop@p]+700'])
R(n, 'res', 'Reserves & surplus', K([40205638, 58598853, 71577824, 102665735, 118276434, 162975162, 189844967]), f='[res@p]+[PL.pat]-[Ratios.div_amt@p]+[prem]')
R(n, 'prem', '  memo: share premium added (ESOP exercise)', f=['2700', '2500'])
R(n, 'nw', 'Net worth', fh='[cap]+[esop]+[res]', f='[cap]+[esop]+[res]', bold=True)
R(n, 'dep', 'Deposits', K([261639285, 359793142, 525846206, 693649864, 871821164, 1242685438, 1526611635]), f='[dep@p]*(1+[dep_g])', bold=True)
R(n, 'dep_g', '  growth', fh='[dep]/[dep@p]-1', f=['0.265', '0.25'], fmt='p', first=False)
R(n, 'ca', '  Current deposits', K([11139476, 16322239, 25692059, 36797512, 53381315, 69971786, 93591814]), f='[dep]*[ca_r]')
R(n, 'sa', '  Savings deposits', K([26733587, 66432170, 170390664, 229802792, 237881496, 292557856, 339982208]), f='[dep]*([casa_r]-[ca_r])')
R(n, 'td', '  Term deposits', fh='[dep]-[ca]-[sa]', f='[dep]-[ca]-[sa]')
R(n, 'ca_r', '  CA ratio', fh='[ca]/[dep]', f=['0.062', '0.062'], fmt='p')
R(n, 'casa_r', '  CASA ratio', fh='([ca]+[sa])/[dep]', f=['0.29', '0.295'], fmt='p')
R(n, 'bor', 'Borrowings', K([103353236, 70296957, 59907786, 62986521, 54793721, 116599024, 138715447]), f=['155000', '175000'], bold=True)
R(n, 'oth_l', 'Other liabilities & provisions', K([12670078, 23070802, 29883872, 35751362, 42046499, 47509383, 52912379]), f='[oth_l@p]*(1+[oth_l_g])')
R(n, 'oth_l_g', '  growth', fh='[oth_l]/[oth_l@p]-1', f=['0.19', '0.25'], fmt='p', first=False)
R(n, 'tot_l', 'Total capital & liabilities', fh='[nw]+[dep]+[bor]+[oth_l]', f='[nw]+[dep]+[bor]+[oth_l]', bold=True)
S(n, 'Assets')
R(n, 'cash', 'Cash & balances with RBI (forecast: balancing item)', K([10496369, 15693478, 24684072, 89160930, 46380094, 86046221, 69732602]), f='[tot_l]-[banks]-[inv]-[adv]-[fa]-[oth_a]')
R(n, 'banks', 'Balances with banks & call money', K([23200417, 32119877, 34601078, 5090793, 17383249, 8617397, 15501495]), f='[dep]*0.01')
R(n, 'inv', 'Investments', K([106682153, 108154139, 153065043, 200720099, 271333653, 378475235, 447936513]), f='[dep]*[inv_r]', bold=True)
R(n, 'gsec', '  of which government securities', K([76432096, 77807715, 110543135, 161553788, 212212139, 288897292, 323427575]), f='[inv]*[gsec@p]/[inv@p]')
R(n, 'inv_r', '  investments / deposits', fh='[inv]/[dep]', f=['0.27', '0.27'], fmt='p')
R(n, 'adv', 'Advances (net)', K([269924154, 346089142, 460952564, 584215441, 731626547, 1070924845, 1342756310]), f='[adv@p]*(1+[adv_g])', bold=True)
R(n, 'adv_g', '  growth', fh='[adv]/[adv@p]-1', f=['0.255', '0.24'], fmt='p', first=False)
R(n, 'cd', '  credit-deposit ratio', fh='[adv]/[dep]', f='[adv]/[dep]', fmt='p')
R(n, 'fa', 'Fixed assets', K([4479983, 4823685, 6225713, 7401394, 8515924, 9124652, 14363820]), f=['[fa@p]*1.20', '[fa@p]*1.18'])
R(n, 'oth_a', 'Other assets', K([6647634, 9032738, 11249534, 15572527, 19017232, 25268312, 27683941]), f=['[oth_a@p]*1.25', '[oth_a@p]*1.23'])
R(n, 'tot_a', 'Total assets', fh='[cash]+[banks]+[inv]+[adv]+[fa]+[oth_a]', f='[cash]+[banks]+[inv]+[adv]+[fa]+[oth_a]', bold=True)
R(n, 'chk', 'Check: assets less liabilities (should be 0)', fh='ROUND([tot_a]-[tot_l],1)', f='ROUND([tot_a]-[tot_l],1)', fmt='n1')
R(n, 'cash_r', 'Check: cash & RBI as % of deposits', fh='[cash]/[dep]', f='[cash]/[dep]', fmt='p')
R(n, 'cont', 'Contingent liabilities', K([13600492, 12208441, 21076078, 34985941, 48062523, 73696012, 130473431]))

# ------------------------------------------------------------------ Asset quality
n = 'AQ'; sheet(n, 'Asset quality (Rs Mn)', ACOL, hdr)
R(n, 'g_open', 'Opening gross NPA', C([470.14, 457.78, 1502.83, 924.38, 981.31, 1237.40, 2477.03]), f='[g_close@p]')
R(n, 'amalg', 'Added on amalgamation (Fincare SFB)', C([0, 0, 0, 0, 0, 199.54, 0]), f=['0', '0'])
R(n, 'slip', 'Additions (slippages)', C([617.03, 1285.78, 1442.12, 1239.88, 1698.19, 3796.07, 4050.77]), f='[slip_r]*[gadv@p]')
R(n, 'upg', 'Upgradations', C([525.73, 96.52, 1723.23, 931.57, 816.94, 1252.07, 1509.27]), f='([g_open]+[slip])*[upg_r]')
R(n, 'recv', 'Recoveries', C([56.53, 29.60, 109.73, 60.89, 220.15, 332.74, 572.95]), f='([g_open]+[slip])*[rec_r]')
R(n, 'wo', 'Write-offs (technical + other)', C([47.13, 114.61, 187.61, 190.49, 405.01, 1171.17, 1689.95]), f='([g_open]+[slip])*[wo_r]')
R(n, 'g_close', 'Closing gross NPA', fh='[g_open]+[amalg]+[slip]-[upg]-[recv]-[wo]', f='[g_open]+[amalg]+[slip]-[upg]-[recv]-[wo]', bold=True)
R(n, 'nnpa', 'Net NPA', C([217.30, 755.46, 230.85, 245.16, 400.99, 791.35, 989.90]), f='[g_close]*(1-[pcr])', bold=True)
R(n, 'gadv', 'Gross advances', C([27232.90, 35356.29, 46788.79, 59157.70, 73999.07, 108778.18, 136041.37]), f='[BS.adv]+([g_close]-[nnpa])')
S(n, 'Ratios')
R(n, 'gnpa_r', 'Gross NPA %', fh='[g_close]/[gadv]', f='[g_close]/[gadv]', fmt='p2')
R(n, 'nnpa_r', 'Net NPA %', fh='[nnpa]/[BS.adv]', f='[nnpa]/[BS.adv]', fmt='p2')
R(n, 'pcr', 'Provision coverage (ex technical write-off)', fh='1-[nnpa]/[g_close]', f=['0.60', '0.62'], fmt='p')
R(n, 'slip_r', 'Slippage / opening gross advances', fh='[slip]/[gadv@p]', f=['0.032', '0.031'], fmt='p2', first=False)
R(n, 'upg_r', 'Upgrades / (opening GNPA + slippage)', fh='[upg]/([g_open]+[slip])', f=['0.22', '0.22'], fmt='p')
R(n, 'rec_r', 'Recoveries / (opening GNPA + slippage)', fh='[recv]/([g_open]+[slip])', f=['0.09', '0.09'], fmt='p')
R(n, 'wo_r', 'Write-offs / (opening GNPA + slippage)', fh='[wo]/([g_open]+[slip])', f=['0.22', '0.22'], fmt='p')
R(n, 'credit', 'Credit cost / average advances', fh='[PL.prov]/AVERAGE([BS.adv@p],[BS.adv])', f='[PL.prov]/AVERAGE([BS.adv@p],[BS.adv])', fmt='p2', first=False)
R(n, 'nnpa_nw', 'Net NPA / net worth', fh='[nnpa]/[BS.nw]', f='[nnpa]/[BS.nw]', fmt='p')

# ------------------------------------------------------------------ Yields & costs
n = 'YC'; sheet(n, 'Yields, costs and margins (simple average of opening and closing balances)', ACOL, hdr)
def avg(k): return 'AVERAGE([BS.%s@p],[BS.%s])' % (k, k)
for key, lab, src in [('avg_adv', 'Average advances', 'adv'), ('avg_inv', 'Average investments', 'inv'),
                      ('avg_dep', 'Average deposits', 'dep'), ('avg_bor', 'Average borrowings', 'bor'),
                      ('avg_assets', 'Average total assets', 'tot_a'), ('avg_nw', 'Average net worth', 'nw')]:
    R(n, key, lab, fh=avg(src), f=avg(src), first=False)
R(n, 'avg_iea', 'Average interest-earning assets (advances, investments, bank balances)',
  fh='[avg_adv]+[avg_inv]+AVERAGE([BS.banks@p],[BS.banks])', f='[avg_adv]+[avg_inv]+AVERAGE([BS.banks@p],[BS.banks])', first=False)
S(n, 'Yields and costs (forecast inputs in shaded cells)')
R(n, 'y_adv', 'Yield on average net advances', fh='[PL.int_adv]/[avg_adv]', f=['0.131', '0.131'], fmt='p2', first=False)
R(n, 'y_inv', 'Yield on average investments', fh='[PL.int_inv]/[avg_inv]', f=['0.067', '0.067'], fmt='p2', first=False)
R(n, 'y_oth', 'RBI / inter-bank interest, % of avg deposits', fh='[PL.int_rbi]/[avg_dep]', f=['0.0007', '0.0007'], fmt='p2', first=False)
R(n, 'y_oth2', 'Other interest income, % of avg deposits', fh='[PL.int_oth]/[avg_dep]', f=['0.0012', '0.0012'], fmt='p2', first=False)
R(n, 'c_dep', 'Cost of average deposits', fh='[PL.x_dep]/[avg_dep]', f=['0.0609', '0.0622'], fmt='p2', first=False)
R(n, 'c_bor', 'Cost of average borrowings', fh='([PL.x_rbi]+[PL.x_oth])/[avg_bor]', f=['0.0755', '0.0765'], fmt='p2', first=False)
S(n, 'Margins')
R(n, 'nim_iea', 'NIM on average interest-earning assets (model)', fh='[PL.nii]/[avg_iea]', f='[PL.nii]/[avg_iea]', fmt='p2', first=False)
R(n, 'nim_ta', 'NII / average total assets', fh='[PL.nii]/[avg_assets]', f='[PL.nii]/[avg_assets]', fmt='p2', first=False)
R(n, 'nim_rep', 'Memo: reported NIM (bank basis, incl. off-book)', [None, None, None, None, None, 0.0594, 0.0565], fmt='p2')

# ------------------------------------------------------------------ Capital & operations
n = 'CapOps'; sheet(n, 'Capital adequacy (Rs Mn) and operating data', ACOL, hdr)
R(n, 't1', 'Tier I capital', C([None, 6024.36, 7171.70, 10568.91, 11972.37, 16339.28, 19590.83]), f='[t1@p]+([BS.nw]-[BS.nw@p])-([BS.esop]-[BS.esop@p])-1000')
R(n, 't2', 'Tier II capital', C([None, 513.52, 472.39, 878.62, 800.80, 1726.26, 2117.74]), f=['21000', '23000'])
R(n, 'tc', 'Total capital', fh='[t1]+[t2]', f='[t1]+[t2]', bold=True, first=False)
R(n, 'rwa', 'Risk-weighted assets', C([None, 27972.82, 36416.69, 48519.30, 63684.83, 90072.23, 116233.98]), f='[BS.tot_a]*[rwa_d]')
R(n, 'rwa_d', 'RWA / total assets', fh='[rwa]/[BS.tot_a]', f=['0.60', '0.60'], fmt='p', first=False)
R(n, 't1_r', 'Tier I ratio', [0.1836], fh='[t1]/[rwa]', f='[t1]/[rwa]', fmt='p2')
R(n, 't2_r', 'Tier II ratio', [0.0363], fh='[t2]/[rwa]', f='[t2]/[rwa]', fmt='p2')
R(n, 'crar', 'CRAR', fh='[t1_r]+[t2_r]', f='[t1_r]+[t2_r]', fmt='p2', bold=True)
S(n, 'Operating data')
R(n, 'tp', 'Touchpoints (nos.)', [647, 744, 919, 1027, 1074, 2456, 2790], f=['3300', '3750'])
R(n, 'emp', 'Employees (nos.)', [17112, 22484, 27817, 28320, 29738, 50946, 59207], f=['66500', '74000'])
R(n, 'biz_tp', 'Business (deposits + advances) per touchpoint', fh='([BS.dep]+[BS.adv])/[tp]', f='([BS.dep]+[BS.adv])/[tp]', fmt='n1')
R(n, 'biz_emp', 'Business per employee', fh='([BS.dep]+[BS.adv])/[emp]', f='([BS.dep]+[BS.adv])/[emp]', fmt='n1')
R(n, 'cost_emp', 'Employee cost per employee', fh='[PL.staff]/[emp]', f='[PL.staff]/[emp]', fmt='r')
R(n, 'pat_emp', 'Net profit per employee', fh='[PL.pat]/[emp]', f='[PL.pat]/[emp]', fmt='r')

# ------------------------------------------------------------------ Ratios rows
n = 'Ratios'
S(n, 'Per share (adjusted for 1:1 bonus of FY23)')
R(n, 'sh', 'Shares outstanding, period end (mn, actual)', fh='[BS.cap]/10', f='[BS.cap]/10', fmt='n1')
R(n, 'adj', 'Bonus adjustment factor', [2, 2, 2, 1, 1, 1, 1], f=['1', '1'], fmt='n')
R(n, 'sh_adj', 'Adjusted shares (mn)', fh='[sh]*[adj]', f='[sh]*[adj]', fmt='n1')
R(n, 'eps', 'EPS (Rs; actuals = reported basic, bonus-adjusted)', [11.39, 19.10, 18.03, 21.86, 22.98, 28.32, 35.40], fh='[PL.pat]/AVERAGE([sh_adj@p],[sh_adj])', f='[PL.pat]/AVERAGE([sh_adj@p],[sh_adj])', fmt='r', first=False)
R(n, 'bvps', 'Book value per share (Rs, bank basis: net worth incl. ESOP)', fh='[BS.nw]/[sh_adj]', f='[BS.nw]/[sh_adj]', fmt='r')
R(n, 'abvps', 'Adjusted book value per share (Rs, less net NPA)', fh='([BS.nw]-[AQ.nnpa])/[sh_adj]', f='([BS.nw]-[AQ.nnpa])/[sh_adj]', fmt='r')
R(n, 'dps', 'Dividend per share declared for the year (Rs)', [0, 0, 0.5, 1, 1, 1, 1], f=['1', '1'], fmt='r')
R(n, 'div_amt', 'Dividend amount (paid in following year)', fh='[dps]*[sh_adj]', f='[dps]*[sh_adj]', fmt='n')
S(n, 'Profitability')
R(n, 'roa', 'Return on average assets', fh='[PL.pat]/[YC.avg_assets]', f='[PL.pat]/[YC.avg_assets]', fmt='p2', first=False)
R(n, 'roe', 'Return on average equity', fh='[PL.pat]/[YC.avg_nw]', f='[PL.pat]/[YC.avg_nw]', fmt='p', first=False)
R(n, 'nim', 'NIM on average interest-earning assets (model)', fh='[YC.nim_iea]', f='[YC.nim_iea]', fmt='p2', first=False)
R(n, 'ci', 'Cost to income', fh='[PL.opex]/[PL.tot_inc]', f='[PL.opex]/[PL.tot_inc]', fmt='p')
R(n, 'ca', 'Cost to average assets', fh='[PL.opex]/[YC.avg_assets]', f='[PL.opex]/[YC.avg_assets]', fmt='p2', first=False)
R(n, 'oi_sh', 'Other income / net total income', fh='[PL.oi]/[PL.tot_inc]', f='[PL.oi]/[PL.tot_inc]', fmt='p')
S(n, 'DuPont (% of average total assets)')
for key, lab, num in [('d_nii', 'Net interest income', 'nii'), ('d_oi', 'Other income', 'oi'), ('d_opex', 'Operating expenses', 'opex'),
                      ('d_prov', 'Provisions', 'prov'), ('d_tax', 'Tax', 'tax'), ('d_pat', 'Return on assets', 'pat')]:
    R(n, key, lab, fh='[PL.%s]/[YC.avg_assets]' % num, f='[PL.%s]/[YC.avg_assets]' % num, fmt='p2', first=False)
R(n, 'lev', 'Leverage (average assets / average equity)', fh='[YC.avg_assets]/[YC.avg_nw]', f='[YC.avg_assets]/[YC.avg_nw]', fmt='x', first=False)
S(n, 'Growth, balance sheet, quality, capital')
for key, lab, ref, fmt in [('g_adv', 'Advances growth', 'BS.adv_g', 'p'), ('g_dep', 'Deposit growth', 'BS.dep_g', 'p'),
                           ('g_nii', 'NII growth', 'PL.nii_g', 'p'), ('g_pat', 'Net profit growth', 'PL.pat_g', 'p'),
                           ('casa', 'CASA ratio', 'BS.casa_r', 'p'), ('cdr', 'Credit-deposit ratio', 'BS.cd', 'p'),
                           ('gnpa', 'Gross NPA', 'AQ.gnpa_r', 'p2'), ('nnpa', 'Net NPA', 'AQ.nnpa_r', 'p2'),
                           ('pcr', 'Provision coverage', 'AQ.pcr', 'p'), ('cc', 'Credit cost / avg advances', 'AQ.credit', 'p2'),
                           ('t1', 'Tier I ratio', 'CapOps.t1_r', 'p2'), ('crar', 'CRAR', 'CapOps.crar', 'p2')]:
    R(n, key, lab, fh='[%s]' % ref, f='[%s]' % ref, fmt=fmt, first=(key not in ('g_adv', 'g_dep', 'g_nii', 'g_pat', 'cc')))
S(n, 'Valuation at current market price')
R(n, 'pe', 'P/E (x)', fh='Valuation!$B$4/[eps]', f='Valuation!$B$4/[eps]', fmt='x', first=False)
R(n, 'pbv', 'P/BV (x)', fh='Valuation!$B$4/[bvps]', f='Valuation!$B$4/[bvps]', fmt='x')
R(n, 'pabv', 'P/ABV (x)', fh='Valuation!$B$4/[abvps]', f='Valuation!$B$4/[abvps]', fmt='x')
R(n, 'dy', 'Dividend yield', fh='[dps]/Valuation!$B$4', f='[dps]/Valuation!$B$4', fmt='p2')

# ------------------------------------------------------------------ Quarterly
qh = QTRS
n = 'Qtrly'; sheet(n, 'Quarterly performance (Rs Mn; investor presentation basis)', QCOL, qh)
S(n, 'Profit & loss')
R(n, 'ie', 'Interest earned', C([4378, 4511, 4727, 5019, 5303, 5612]))
R(n, 'ix', 'Interest expended', C([2334, 2367, 2386, 2437, 2607, 2792]))
R(n, 'nii', 'Net interest income', fh='[ie]-[ix]', bold=True)
R(n, 'fee_loan', '  Loan processing & other fees', C([262, 319, 342, 375, 344, 375]))
R(n, 'fee_bank', '  General banking, cross-sell & deposit fees', C([157, 223, 249, 242, 186, 215]))
R(n, 'fee_card', '  Credit card', C([57, 56, 65, 85, 99, 94]))
R(n, 'fee_oth', '  Transaction banking, forex & misc.', C([35, 36, 41, 45, 51, 53]))
R(n, 'treas', '  Treasury', C([300, 79, 27, -17, 9, 34]))
R(n, 'oi', 'Other income', fh='SUM([fee_loan]:[treas])', bold=True)
R(n, 'staff', 'Employee cost', C([866, 919, 999, 1045, 1064, 1094]))
R(n, 'oox', 'Other operating expenses', C([678, 729, 831, 917, 885, 983]))
R(n, 'opex', 'Operating expenses', fh='[staff]+[oox]', bold=True)
R(n, 'ppop', 'Pre-provision operating profit', fh='[nii]+[oi]-[opex]', bold=True)
R(n, 'prov', 'Provisions', C([533, 481, 331, 269, 371, 359]))
R(n, 'excp', 'Exceptional item (pre-tax, Labour Code)', C([0, 0, 20, 0, 0, 0]))
R(n, 'pbt', 'Profit before tax', fh='[ppop]-[prov]-[excp]', bold=True)
R(n, 'tax', 'Tax', C([198, 168, 216, 250, 268, 297]))
R(n, 'pat', 'Net profit', fh='[pbt]-[tax]', bold=True)
S(n, 'Balance sheet (period end)')
R(n, 'nw', 'Shareholders\' funds', C([17800, 18316, 19085, 19974, 20885, 21810]))
R(n, 'dep', 'Deposits', C([127696, 132509, 138415, 152661, 157727, 170460]))
R(n, 'casa_r', 'CASA ratio', [0.292, 0.294, 0.289, 0.284, 0.288, 0.295], fmt='p')
R(n, 'bor', 'Borrowings', C([10649, 10319, 12022, 13872, 13419, 14239]))
R(n, 'oth_l', 'Other liabilities', C([4668, 4397, 4530, 5291, 5093, 5295]))
R(n, 'tot_l', 'Total liabilities', fh='[nw]+[dep]+[bor]+[oth_l]', bold=True)
R(n, 'cash', 'Cash & bank balances', C([8510, 7305, 6576, 8523, 8483, 10865]))
R(n, 'inv', 'Investments', C([38344, 38382, 39793, 44794, 45793, 47530]))
R(n, 'adv', 'Advances (net)', C([109834, 115705, 123420, 134276, 138572, 148508]))
R(n, 'fa', 'Fixed assets', C([1276, 1322, 1378, 1436, 1473, 1543]))
R(n, 'oth_a', 'Other assets', C([2850, 2828, 2886, 2768, 2803, 3358]))
R(n, 'tot_a', 'Total assets', fh='[cash]+[inv]+[adv]+[fa]+[oth_a]', bold=True)
R(n, 'chk', 'Check: assets less liabilities (rounding)', fh='[tot_a]-[tot_l]', fmt='n')
S(n, 'Gross loan portfolio (incl. off-book)')
R(n, 'g_ret', 'Retail secured (wheels, mortgages, gold)', C([78739, 82735, 87773, 92742, 96485, 100849]))
R(n, 'g_com', 'Commercial banking', C([24501, 25446, 27743, 30968, 32789, 35356]))
R(n, 'g_inc', 'Inclusive banking (mainly MFI)', C([6506, 6458, 6606, 7150, 7488, 7933]))
R(n, 'g_dig', 'Digital unsecured (cards, PL)', C([3051, 2907, 2835, 2949, 3145, 3575]))
R(n, 'g_oth', 'Others', C([4827, 5331, 4940, 6518, 4343, 6056]))
R(n, 'glp', 'Gross loan portfolio', fh='SUM([g_ret]:[g_oth])', bold=True)
R(n, 'unsec', 'Unsecured share (inclusive + digital)', fh='([g_inc]+[g_dig])/[glp]', fmt='p')
S(n, 'Asset quality')
R(n, 'g_open', 'Opening gross NPA', C([2477, 2751, 2835, 2881, 2756, 2948]))
R(n, 'add', 'Additions', C([1027, 908, 791, 659, 798, 906]))
R(n, 'red', 'Recoveries, upgrades & write-offs', C([753, 824, 745, 784, 605, 866]))
R(n, 'gnpa', 'Closing gross NPA', C([2751, 2835, 2881, 2756, 2948, 2988]))
R(n, 'nnpa', 'Net NPA', C([971, 1016, 1091, 990, 1060, 1205]))
R(n, 'gnpa_r', 'Gross NPA % (reported)', [0.0247, 0.0241, 0.0230, 0.0203, 0.0210, 0.0199], fmt='p2')
R(n, 'nnpa_r', 'Net NPA % (reported)', [0.0088, 0.0088, 0.0088, 0.0074, 0.0076, 0.0081], fmt='p2')
R(n, 'pcr', 'Provision coverage (ex technical w/off)', fh='1-[nnpa]/[gnpa]', fmt='p')
S(n, 'Ratios (reported by the bank)')
R(n, 'nim', 'NIM', [0.054, 0.055, 0.057, 0.0596, 0.059, 0.058], fmt='p2')
R(n, 'yld', 'Gross advance yield', [0.141, 0.139, 0.138, 0.138, 0.137, 0.136], fmt='p2')
R(n, 'cof', 'Cost of funds', [0.0708, 0.0683, 0.0661, 0.0649, 0.0648, 0.0641], fmt='p2')
R(n, 't1', 'Tier I ratio', [0.182, 0.181, 0.171, 0.169, 0.171, 0.168], fmt='p2')
R(n, 'crar', 'CRAR', [0.200, 0.200, 0.190, 0.187, 0.189, 0.185], fmt='p2')
R(n, 'ci', 'Cost to income (computed)', fh='[opex]/([nii]+[oi])', fmt='p')
R(n, 'roa', 'RoA, annualised (simple average assets)', fh='[pat]*4/AVERAGE([tot_a@p],[tot_a])', fmt='p2', first=False)
R(n, 'roe', 'RoE, annualised (simple average equity)', fh='[pat]*4/AVERAGE([nw@p],[nw])', fmt='p', first=False)

# ------------------------------------------------------------------ resolve & write
ROW = {}
for name, s in SHEETS.items():
    r = 4
    for row in s['rows']:
        row['r'] = r
        if row['kind'] == 'row':
            ROW[(name, row['key'])] = r
        r += 1

TITLE = {'AQ': 'Asset Quality', 'YC': 'Yields & Costs', 'CapOps': 'Capital & Ops'}
def tab(n): return TITLE.get(n, n)
def q(n):
    t = tab(n)
    return "'%s'" % t if (' ' in t or '&' in t) else t

def resolve(expr, cur, cols, i):
    def sub(m):
        body = m.group(1); prev = body.endswith('@p')
        if prev: body = body[:-2]
        sh, key = body.split('.') if '.' in body else (cur, body)
        if prev and i == 0: raise IndexError
        col = cols[i - 1] if prev else cols[i]
        ref = '%s%d' % (col, ROW[(sh, key)])
        return ref if sh == cur else '%s!%s' % (q(sh), ref)
    return '=' + re.sub(r'\[([A-Za-z0-9_.@]+)\]', sub, expr)

wb = Workbook(); wb.remove(wb.active)
order = ['Ratios', 'PL', 'BS', 'Qtrly', 'AQ', 'YC', 'CapOps']
for name in order:
    s = SHEETS[name]; ws = wb.create_sheet(tab(name)); cols = s['cols']
    ws['A1'] = 'AU Small Finance Bank Ltd - ' + s['title']; ws['A1'].font = Font(bold=True, size=13)
    ws['A2'] = 'Standalone (the bank has no subsidiaries). Blue = reported input; black = formula; shaded = forecast assumption.'
    ws['A2'].font = Font(italic=True, size=9)
    ws['A3'] = 'Rs Mn' ; ws['A3'].fill = HFILL; ws['A3'].font = HFONT
    for c, h in zip(cols, s['headers']):
        ws[c + '3'] = h; ws[c + '3'].fill = HFILL; ws[c + '3'].font = HFONT; ws[c + '3'].alignment = Alignment(horizontal='right')
    annual = cols == ACOL
    for row in s['rows']:
        r = row['r']; a = ws.cell(r, 1, row['label'])
        if row['kind'] == 'sec':
            for c in ['A'] + cols: ws[c + str(r)].fill = SFILL
            a.font = BOLD; continue
        if row['bold']: a.font = BOLD
        for i, c in enumerate(cols):
            cell = ws[c + str(r)]; val = None; is_input = False
            fc = annual and i >= 7
            if fc:
                f = row['f']
                if f is not None:
                    e = f[i - 7] if isinstance(f, list) else f
                    val = resolve(e, name, cols, i)
                    if isinstance(f, list) and '[' not in e:
                        val = float(e); cell.fill = AFILL; is_input = True
                    elif isinstance(f, list):
                        cell.fill = AFILL
            else:
                h = row['hist']
                if h is not None and i < len(h) and h[i] is not None:
                    val = h[i]; is_input = True
                elif row['fh'] is not None and not (i == 0 and not row['first']):
                    # ratios computed from data absent in FY20 stay blank
                    if not (name == 'CapOps' and i == 0 and row['key'] in ('t1_r', 't2_r', 'tc', 'rwa_d')):
                        try: val = resolve(row['fh'], name, cols, i)
                        except IndexError: val = None
            if val is not None:
                cell.value = val
                cell.number_format = FMT[row['fmt']]
                cell.font = Font(color='0000FF' if is_input else '000000', bold=row['bold'])
    ws.column_dimensions['A'].width = 58
    for c in cols: ws.column_dimensions[c].width = 13
    ws.freeze_panes = 'B4'
    if annual:
        for r in range(3, ws.max_row + 1):
            ws['I%d' % r].border = Border(left=Side(style='medium', color='1F4E78'))

# quarterly extras: growth, half-year and H2 bridge
ws = wb['Qtrly']
for c, h in zip(['H', 'I', 'K', 'L', 'M', 'N'], ['YoY', 'QoQ', 'H1FY26', 'H1FY27', 'H2FY27E implied', 'FY27E']):
    ws[c + '3'] = h; ws[c + '3'].fill = HFILL; ws[c + '3'].font = HFONT; ws.column_dimensions[c].width = 15
qr = lambda k: ROW[('Qtrly', k)]
for k in ['ie', 'ix', 'nii', 'fee_loan', 'fee_bank', 'fee_card', 'fee_oth', 'treas', 'oi', 'staff', 'oox', 'opex', 'ppop', 'prov', 'pbt', 'tax', 'pat',
          'nw', 'dep', 'bor', 'adv', 'inv', 'tot_a', 'glp', 'g_ret', 'g_com', 'g_inc', 'g_dig', 'gnpa', 'nnpa']:
    r = qr(k)
    ws['H%d' % r] = '=IFERROR(G{0}/C{0}-1,"-")'.format(r); ws['I%d' % r] = '=IFERROR(G{0}/F{0}-1,"-")'.format(r)
    ws['H%d' % r].number_format = ws['I%d' % r].number_format = FMT['p']
pl_map = {'ie': 'int_earned', 'ix': 'int_exp', 'nii': 'nii', 'oi': 'oi', 'opex': 'opex', 'ppop': 'ppop', 'prov': 'prov', 'pbt': 'pbt', 'tax': 'tax', 'pat': 'pat'}
for k, p in pl_map.items():
    r = qr(k)
    ws['K%d' % r] = '=B{0}+C{0}'.format(r); ws['L%d' % r] = '=F{0}+G{0}'.format(r)
    ws['N%d' % r] = '=PL!I%d' % ROW[('PL', p)]; ws['M%d' % r] = '=N{0}-L{0}'.format(r)
    for c in 'KLMN': ws[c + str(r)].number_format = FMT['n']

# ------------------------------------------------------------------ Valuation
v = wb.create_sheet('Valuation')
v['A1'] = 'AU Small Finance Bank Ltd - Valuation (P/ABV)'; v['A1'].font = Font(bold=True, size=13)
rows = [(4, 'Current market price (Rs), BSE 4-Dec-2026 15:36', 962.50, FMT['r'], True),
        (5, 'Target P/ABV multiple (x) - assumption, to be confirmed', 3.0, FMT['x'], True),
        (6, 'FY28E adjusted book value per share (Rs)', '=Ratios!J%d' % ROW[('Ratios', 'abvps')], FMT['r'], False),
        (7, 'Target price (Rs)', '=B5*B6', FMT['r'], False),
        (8, 'Upside / (downside)', '=B7/B4-1', FMT['p'], False),
        (9, 'Market capitalisation (Rs Mn)', '=B4*Ratios!H%d' % ROW[('Ratios', 'sh')], FMT['n'], False),
        (10, 'Implied P/E on FY28E at target (x)', '=B7/Ratios!J%d' % ROW[('Ratios', 'eps')], FMT['x'], False)]
for r, lab, val, fmt, inp in rows:
    v.cell(r, 1, lab); c = v.cell(r, 2, val); c.number_format = fmt
    if inp: c.fill = AFILL; c.font = BLUE
v['A12'] = 'Sensitivity: target price (Rs) by multiple and FY28E ABV change'; v['A12'].font = BOLD
v['A13'] = 'P/ABV multiple (down) / ABV change (across)'
for j, d in enumerate([-0.05, 0, 0.05]):
    c = v.cell(13, 2 + j, d); c.number_format = '0.0%'; c.font = BOLD
for i, m in enumerate([2.5, 2.75, 3.0, 3.25, 3.5]):
    c = v.cell(14 + i, 1, m); c.number_format = FMT['x']
    for j in range(3):
        col = CL(2 + j)
        v.cell(14 + i, 2 + j, '=$A%d*$B$6*(1+%s$13)' % (14 + i, col)).number_format = FMT['n']
v.column_dimensions['A'].width = 58
for c in 'BCD': v.column_dimensions[c].width = 14

# ------------------------------------------------------------------ Guidance map
g = wb.create_sheet('Q2FY27 Guidance Map')
g['A1'] = 'AU Small Finance Bank - Q2FY27 guidance mapped to model drivers'; g['A1'].font = Font(bold=True, size=13)
head = ['Parameter', 'Management guidance (Q2FY27 call, 24-Oct-2026)', 'Model driver (cell)', 'FY27E', 'FY28E', 'How applied / comment']
for j, h in enumerate(head):
    c = g.cell(3, 1 + j, h); c.font = BOLD; c.fill = SFILL; c.alignment = Alignment(wrap_text=True, vertical='top')
def G(param, guide, sh, key, fmt, comment):
    r = g.max_row + 1
    g.cell(r, 1, param); g.cell(r, 2, guide); g.cell(r, 6, comment)
    if sh:
        rr = ROW[(sh, key)]
        g.cell(r, 3, '%s row %d (cols I, J)' % (tab(sh), rr))
        g.cell(r, 4, '=%s!I%d' % (q(sh), rr)).number_format = FMT[fmt]
        g.cell(r, 5, '=%s!J%d' % (q(sh), rr)).number_format = FMT[fmt]
    for j in range(1, 7): g.cell(r, j).alignment = Alignment(wrap_text=True, vertical='top')
G('Loan growth', 'Target about 25% YoY; 2-2.5x nominal GDP; depends on conditions', 'BS', 'adv_g', 'p', 'Q2FY27 GLP +25% YoY, net advances +28%.')
G('Deposit growth', 'Faster than or in line with loan growth', 'BS', 'dep_g', 'p', 'Q2FY27 deposits +29% YoY; kept slightly above loan growth.')
G('CASA ratio', 'No number given', 'BS', 'casa_r', 'p', 'Q2FY27 29.5% (partly transactional current-account flows).')
G('Credit-deposit ratio', 'No number given', 'BS', 'cd', 'p', 'Reported CD ex-refinance 80%.')
G('Yield on advances', '30% floating book reprices over 3-4 months after the 25 bp repo hike; 70% fixed', 'YC', 'y_adv', 'p2', 'Model yield is on average NET advances, not the reported gross-advance yield (13.6% in Q2).')
G('Cost of deposits', 'Depends on liquidity and competition; rates have started to rise', 'YC', 'c_dep', 'p2', 'Small increase in FY28E.')
G('NIM', 'No number given; loan spreads stable in Q2', 'YC', 'nim_iea', 'p2', 'Model basis differs from reported NIM (5.8% in H1FY27).')
G('Net interest income growth', 'Not guided', 'PL', 'nii_g', 'p', 'H1FY27 +32% YoY.')
G('Cost to assets', 'To improve YoY on a full-year basis', 'Ratios', 'ca', 'p2', 'Compare FY26A in Ratios column H. Model includes guarantee premium.')
G('Cost to income', 'Not guided', 'Ratios', 'ci', 'p', '')
G('Credit cost (% of avg total assets)', 'Close to 90 bps for FY27; H1 73-74 bps (81 incl. CGFMU premium); 90-100 bps through the cycle', 'Ratios', 'd_prov', 'p2', 'Driver is PL provisions % of avg net advances; this row restates it on average assets, excluding CGFMU premium (booked in opex).')
G('Gross NPA', 'No number given', 'AQ', 'gnpa_r', 'p2', 'Q2FY27 1.99%.')
G('Net NPA / PCR', 'PCR is not targeted', 'AQ', 'nnpa_r', 'p2', 'PCR assumed 60% / 62%.')
G('Return on assets', 'No fresh figure on the Q2 call (~1.8% was cited in a question); levers: cost efficiency, funding-cost gap, fee pools', 'Ratios', 'roa', 'p2', 'H1FY27 RoA was 1.7%; model leaves room for rate and insurance-commission risk.')
G('Return on equity', 'Not guided', 'Ratios', 'roe', 'p', '')
G('Net profit growth', 'Not guided', 'PL', 'pat_g', 'p', 'H1FY27 +45% YoY.')
G('Capital', 'Shareholder enabling resolution up to Rs 7,500 crore equity (AGM notice, July 2026)', 'CapOps', 'crar', 'p2', 'NOT modelled. A raise would lift book value and CRAR and lower RoE.')
G('Tax rate', 'Not guided', 'PL', 'tax_rate', 'p', 'H1FY27 25.5%.')
G('Insurance commission consultation', 'Possible 7-8 bps RoA effect if finalised as proposed', None, None, 'p', 'Not modelled separately; FY28E commission growth moderated to 19%.')
G('Universal Bank licence', 'In-principle approval Aug-2025; final application filed Mar-2026', None, None, 'p', 'Not modelled (no change to RWA or priority-sector assumptions).')
g.cell(g.max_row + 2, 1, 'Rs Mn. FY28E values are house assumptions, not guidance. Actuals are on the annual tabs (columns B-H) and Qtrly.').font = Font(italic=True)
for c, w in zip('ABCDEF', [28, 55, 26, 11, 11, 70]): g.column_dimensions[c].width = w
g.freeze_panes = 'A4'

# ------------------------------------------------------------------ Notes
nt = wb.create_sheet('Notes')
nt['A1'] = 'Sources, basis and caveats'; nt['A1'].font = Font(bold=True, size=13)
notes = [
 'Annual actuals FY20-FY26: annual reports FY21-FY26 (BSE filings). FY20 is the comparative column of the FY21 report; FY21 other income is the regrouped comparative in the FY22 report.',
 'Quarterly: investor presentations Q1FY27, Q2FY27 and Q3FY26 (rounded to Rs 1 crore). Q4FY26 comes from the Q1FY27 deck.',
 'Fincare Small Finance Bank merged with effect from 1-Apr-2024, so FY25 onward is not like-for-like with FY24 and earlier.',
 'FY21 other income includes large investment sale gains (treasury), so FY21 profit and RoA are not a run-rate.',
 'FY23 had a 1:1 bonus; FY20-FY22 per-share data are adjusted by a factor of 2.',
 'FY26 reported opex includes Rs 20 crore (pre-tax) Labour Code provision; it is shown as exceptional on the Qtrly tab but sits inside opex on the PL tab.',
 'Net NPA for FY22-FY26 is after deducting the Rs 41 crore floating provision, matching the reported ratio.',
 'FY20-FY22 EPS: reported basic EPS halved for the 1:1 bonus. FY20 EPS is reported Rs 22.78 halved.',
 'Reported RoA uses monthly average assets; the model uses a simple average of opening and closing, so it reads slightly differently.',
 'Write-offs combine technical/prudential and other write-offs. Quarterly NPA additions exclude intra-quarter slip-and-recover cases (bank footnote).',
 'Quarterly "transaction banking, forex & misc." combines lines that the Q3FY26 deck showed on a different classification.',
 'Quarterly CASA ratios for Q1FY26-Q3FY26 are computed from CASA balances shown in the presentations.',
 'FY20 capital adequacy is shown as ratios only (absolute capital and RWA were not extracted).',
 'Dividend: Re 1 per share for FY23-FY26; FY22 Re 1 on pre-bonus shares (0.50 adjusted). Dividend is deducted from reserves in the following year.',
 'Forecast balancing item is cash & balances with RBI; check BS rows "Check" stay at zero and positive.',
 'Not modelled: equity raise (Rs 7,500 crore enabling approval), insurance commission rules, Universal Bank transition, securitised/off-book portfolio.',
 'Target multiple on the Valuation tab is a placeholder judgement, not a house view.',
]
for i, t in enumerate(notes):
    c = nt.cell(3 + i, 1, '%d. %s' % (i + 1, t)); c.alignment = Alignment(wrap_text=True, vertical='top')
nt.column_dimensions['A'].width = 140

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print('saved', OUT)
