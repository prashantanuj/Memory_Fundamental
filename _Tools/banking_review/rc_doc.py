import pickle, os, openpyxl
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from PIL import Image
from rc_data import *
IMG = "rc_img"
M = pickle.load(open("rc_M.pkl", "rb")); VAL = pickle.load(open("rc_val.pkl", "rb"))
RED = RGBColor(0xD1, 0x2C, 0x20); BLK = RGBColor(0, 0, 0); BEIGE = 'D9D2C8'
sm = openpyxl.load_workbook(r"D:\AI Work\Result Review\Review sheet - All Banks.xlsx", data_only=True)["Summary"]
SUMV = lambda r, c: sm.cell(r, c).value

# ------------------------------------------------ numbers for text
L = lambda k, seg="All banks", i=-1: M[k][seg][i]
adv, dep = {s: L("adv", s) * 100 for s in M["adv"]}, {s: L("dep", s) * 100 for s in M["dep"]}
adv_q1, adv_q4 = L("adv", "All banks", -2) * 100, L("adv", "All banks", -3) * 100
casa, cd = L("casa"), L("cd"); casa_ch = (casa - L("casa", "All banks", -2)) * 100; cd_ch = (cd - L("cd", "All banks", -2)) * 100
def bankgrowth(tab):
    out = []
    for r in ALL:
        a, b = v(tab, r, "Q2FY27"), v(tab, r, "Q2FY26")
        if a and b: out.append((name(r), (a / b - 1) * 100))
    return sorted(out, key=lambda x: -x[1])
SH = {"Kotak Mahindra Bank": "Kotak Mahindra Bank", "Tamilnad Mercantile Bank": "TMB", "AU Small Finance Bank": "AU Bank", "Bank of Baroda": "Bank of Baroda", "Central Bank of India": "Central Bank", "ICICI Bank Ltd.": "ICICI Bank", "Tamilnad Merchantile Bank": "TMB", "Bandhan Bank": "Bandhan Bank",
      "HDFC Bank Ltd.": "HDFC Bank", "Axis Bank Ltd.": "Axis Bank", "SBI": "SBI", "PNB": "PNB", "Karur Vysya Bank": "KVB", "Federal Bank Ltd.": "Federal Bank", "Union Bank": "Union Bank", "Bank of India": "Bank of India"}
sn = lambda n: SH.get(n, n)
ag = bankgrowth("Advances"); dg = bankgrowth("Deposits")
nii_y, nii_q = SUMV(7, 4) * 100, SUMV(7, 6) * 100
nim = {k: SUMV(r, 2) * 100 for k, r in (("pub", 10), ("pvt", 11), ("all", 12))}
nim_y = {k: SUMV(r, 4) for k, r in (("pub", 10), ("pvt", 11), ("all", 12))}; nim_q = {k: SUMV(r, 6) for k, r in (("pub", 10), ("pvt", 11), ("all", 12))}
oi = SUMV(18, 2); oi_y, oi_q = SUMV(18, 4) * 100, SUMV(18, 6) * 100
ppp = SUMV(24, 2); ppp_y, ppp_q = SUMV(24, 4) * 100, SUMV(24, 6) * 100
pat = SUMV(43, 2); pat_y, pat_q = SUMV(43, 4) * 100, SUMV(43, 6) * 100
g = {k: SUMV(r, 2) for k, r in (("pub", 28), ("pvt", 29), ("all", 30))}; gy = SUMV(30, 4); gq = SUMV(30, 6)
n = {k: SUMV(r, 2) for k, r in (("pub", 34), ("pvt", 35), ("all", 36))}
ci = L("ci"); ci_q = (ci - L("ci", "All banks", -2)) * 100; ci_y = (ci - L("ci", "All banks", -5)) * 100
pp = L("prov_ppp"); pp_q1 = L("prov_ppp", "All banks", -2); pp_y = L("prov_ppp", "All banks", -5)
pcr = L("pcr"); sl = L("slip_ratio"); slabs = M["slip_abs"]["All banks"]; red = M["red"]; ga = M["gnpa_abs"]["All banks"]
# Target = latest quarterly result note (Q2FY27 RU). All other banks are Not Rated.
ACTIVE = {"ICICI Bank": 1795, "HDFC Bank": 1012, "Axis Bank": 1570, "Federal Bank": 397, "City Union Bank": 260, "South Indian Bank": 63, "State Bank of India": 1257}
assert set(ACTIVE) <= {x["name"] for x in VAL}
for x in VAL: x["tp"] = ACTIVE.get(x["name"])
vup = sorted([(d_["name"], (d_["tp"] / d_["cmp"] - 1) * 100) for d_ in VAL if isinstance(d_["tp"], (int, float)) and isinstance(d_["cmp"], (int, float))], key=lambda x: -x[1])
RES3, PA, CNT = pickle.load(open("res3.pkl", "rb"))
NB, NPU, NPV = len(ALL), len(PUB), len(PVT)
# ------------------------------------------------ docx helpers
def shade(cell, hexcol):
    tcPr = cell._tc.get_or_add_tcPr(); sh = OxmlElement("w:shd"); sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), hexcol); tcPr.append(sh)
def borders(tbl, sz=4, color="BBBBBB", inside=True):
    tblPr = tbl._tbl.tblPr; b = OxmlElement("w:tblBorders")
    for e in ("top", "left", "bottom", "right") + (("insideH", "insideV") if inside else ()):
        x = OxmlElement("w:" + e); x.set(qn("w:val"), "single"); x.set(qn("w:sz"), str(sz)); x.set(qn("w:color"), color); b.append(x)
    tblPr.append(b)
def noborders(tbl):
    tblPr = tbl._tbl.tblPr; b = OxmlElement("w:tblBorders")
    for e in ("top", "left", "bottom", "right", "insideH", "insideV"):
        x = OxmlElement("w:" + e); x.set(qn("w:val"), "nil"); b.append(x)
    tblPr.append(b)
def cellmargins(tbl, top=20, bottom=20, left=40, right=40):
    tblPr = tbl._tbl.tblPr; m = OxmlElement("w:tblCellMar")
    for k, vv in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        x = OxmlElement("w:" + k); x.set(qn("w:w"), str(vv)); x.set(qn("w:type"), "dxa"); m.append(x)
    tblPr.append(m)
def para(container, text="", size=9, bold=False, color=None, align=None, italic=False, space_after=3, space_before=0, first=False):
    p = container.paragraphs[0] if first and container.paragraphs and not container.paragraphs[0].text else container.add_paragraph()
    r = p.add_run(text); r.font.size = Pt(size); r.bold = bold; r.italic = italic; r.font.name = "Calibri"
    if color: r.font.color.rgb = color
    if align is not None: p.alignment = align
    pf = p.paragraph_format; pf.space_after = Pt(space_after); pf.space_before = Pt(space_before); pf.line_spacing = 1.0
    return p
def fixed(tbl, widths):
    tbl.autofit = False
    tblPr = tbl._tbl.tblPr; lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
    for row in tbl.rows:
        for c, w in zip(row.cells, widths): c.width = Inches(w)
def mini(cell, title, hdr, rows):
    para(cell, title, 8, True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=1, space_before=3)
    t = cell.add_table(rows=1 + len(rows), cols=len(hdr)); borders(t, 2, "999999", True); cellmargins(t, 10, 10, 20, 20); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    w = [0.62, 0.36, 0.36, 0.36, 0.36, 0.36]
    for j, h_ in enumerate(hdr):
        c = t.rows[0].cells[j]; shade(c, BEIGE); p = c.paragraphs[0]; r = p.add_run(h_); r.bold = True; r.font.size = Pt(5.5); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(0)
    for i, row in enumerate(rows, start=1):
        for j, x in enumerate(row):
            c = t.rows[i].cells[j]; p = c.paragraphs[0]; r = p.add_run(x); r.font.size = Pt(6); r.bold = (j == 0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(0)
    fixed(t, w)
def bullet(cell, head, body):
    p = cell.add_paragraph(); pf = p.paragraph_format; pf.left_indent = Inches(0.14); pf.first_line_indent = Inches(-0.14); pf.space_after = Pt(1); pf.space_before = Pt(5)
    r = p.add_run("\u25aa " + head); r.bold = True; r.font.size = Pt(9.5); r.font.name = "Calibri"
    q = cell.add_paragraph(); q.paragraph_format.left_indent = Inches(0.14); q.paragraph_format.space_after = Pt(2); q.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r2 = q.add_run(body); r2.font.size = Pt(9); r2.font.name = "Calibri"
# ------------------------------------------------ document
d = Document()
sec = d.sections[0]; sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
for a in ("left_margin", "right_margin"): setattr(sec, a, Cm(1.3))
sec.top_margin = Cm(1.0); sec.bottom_margin = Cm(1.2)
st = d.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(9)
sec.different_first_page_header_footer = True
def numfield(p):
    for typ, txt in (("begin", None), (None, " PAGE "), ("end", None)):
        r = p.add_run(); r.font.size = Pt(9)
        if typ: f = OxmlElement("w:fldChar"); f.set(qn("w:fldCharType"), typ); r._r.append(f)
        else: it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = txt; r._r.append(it)
hd = sec.header.add_table(1, 2, Inches(7.4)); noborders(hd); fixed(hd, [0.5, 6.9])
hd.rows[0].cells[0].paragraphs[0].add_run().add_picture("assets/icon.png", width=Inches(0.3))
shade(hd.rows[0].cells[1], BEIGE); hp = hd.rows[0].cells[1].paragraphs[0]; hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
hr_ = hp.add_run("Q2FY27 Banking Review"); hr_.bold = True; hr_.font.size = Pt(9)
sec.header.paragraphs[0].paragraph_format.space_after = Pt(0)
for ft in (sec.footer, sec.first_page_footer):
    fp = ft.paragraphs[0]; fp.text = ""
    t_f = ft.add_table(1, 2, Inches(7.4)); noborders(t_f); fixed(t_f, [6.7, 0.7])
    r0 = t_f.rows[0].cells[0].paragraphs[0].add_run("Sunidhi Research |"); r0.font.size = Pt(9); r0.font.name = "Cambria"
    shade(t_f.rows[0].cells[1], BEIGE); pn = t_f.rows[0].cells[1].paragraphs[0]; pn.alignment = WD_ALIGN_PARAGRAPH.RIGHT; numfield(pn)
h = d.add_table(rows=1, cols=2); noborders(h); fixed(h, [2.6, 4.9])
h.rows[0].cells[0].paragraphs[0].add_run().add_picture("assets/logo.png", width=Inches(1.6))
c = h.rows[0].cells[1]
para(c, "Q2FY27 Banking Review", 20, True, RED, WD_ALIGN_PARAGRAPH.RIGHT, space_after=2, space_before=6, first=True)
para(c, "Credit growth near 20%, asset quality at a multi-year best; private bank margins and CASA remain the pressure points", 10, True, RED, WD_ALIGN_PARAGRAPH.RIGHT, space_after=0)
rule = d.add_paragraph(); rule.paragraph_format.space_after = Pt(2)
pPr = rule._p.get_or_add_pPr(); pb = OxmlElement("w:pBdr"); bt = OxmlElement("w:bottom"); bt.set(qn("w:val"), "single"); bt.set(qn("w:sz"), "24"); bt.set(qn("w:color"), "000000"); pb.append(bt); pPr.append(pb)
bt_ = d.add_table(rows=1, cols=2); noborders(bt_); fixed(bt_, [2.45, 4.95])
left, right = bt_.rows[0].cells
para(left, "Banking", 11, True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0, first=True)
para(left, "Sector Outlook \u2013 Positive", 9, True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
f0 = lambda x: "{:,.0f}".format(x); f1 = lambda x: "{:.1f}%".format(x)
def block(title, rows, kind):
    hdr = ["", "Q2FY27", "Q2FY26", "%yoy", "Q1FY27", "%qoq"] if kind == "pct" else ["", "Q2FY27", "Q2FY26", "yoy bps", "Q1FY27", "qoq bps"]
    out = []
    for name_, r in rows:
        a, b, c_, d_, e = [SUMV(r, k) for k in (2, 3, 4, 5, 6)]
        if kind == "pct": out.append([name_, f0(a), f0(b), f1(c_ * 100), f0(d_), f1(e * 100)])
        elif kind == "nim": out.append([name_, "{:.1f}%".format(a * 100), "{:.1f}%".format(b * 100), "{:.0f}".format(c_), "{:.1f}%".format(d_ * 100), "{:.0f}".format(e)])
        else: out.append([name_, "{:.1f}%".format(a), "{:.1f}%".format(b), "{:.0f}".format(c_), "{:.1f}%".format(d_), "{:.0f}".format(e)])
    mini(left, title, hdr, out)
R3 = lambda s: [("Total - Public", s), ("Total - Private", s + 1), ("Total - All", s + 2)]
block("NII (\u20b9 bn)", R3(5), "pct"); block("Weighted NIM (%)", R3(10), "nim"); block("Other income (\u20b9 bn)", R3(16), "pct")
block("PPP (\u20b9 bn, approx.)", R3(22), "pct"); block("GNPA (%)", R3(28), "pp"); block("NNPA (%)", R3(34), "pp"); block("PAT (\u20b9 bn)", R3(41), "pct")
para(right, f"We have analysed the Q2FY27 results of {NB} banks ({NPU} public sector and {NPV} private sector banks) and the key highlights are as follows:", 9.5, space_after=2, first=True)
bullet(right, "Credit growth accelerates to ~20%; deposits catching up, CASA diluting",
       f"Advances growth for our continuous-history universe of banks rose to {adv['All banks']:.1f}% yoy from {adv_q1:.1f}% in Q1FY27 and {adv_q4:.1f}% in Q4FY26, with private banks at {adv['Private']:.1f}% and public banks at {adv['Public']:.1f}%. "
       f"Deposit growth also stepped up to {dep['All banks']:.1f}% yoy ({dep['Private']:.1f}% private, {dep['Public']:.1f}% public), the fastest in six quarters, and the credit-deposit ratio edged up {cd_ch:.0f} bps qoq to {cd:.1f}% "
       f"({L('cd','Private'):.1f}% private, {L('cd','Public'):.1f}% public). The CASA ratio fell {abs(casa_ch):.0f} bps qoq to {casa:.1f}%, the lowest of the last ten quarters, as term deposits grew faster. "
       f"{sn(ag[0][0])}, {sn(ag[1][0])}, {sn(ag[2][0])} and {sn(ag[3][0])} led growth at {ag[3][1]:.0f}\u2013{ag[0][1]:.0f}% yoy, while {sn(ag[-1][0])} ({ag[-1][1]:.0f}%) and {sn(ag[-2][0])} ({ag[-2][1]:.0f}%) lagged.")
bullet(right, "NII growth strong, but private bank NIM at a ten-quarter low",
       f"NII of \u20b9{SUMV(7,2):,.0f}bn grew {nii_y:.1f}% yoy and {nii_q:.1f}% qoq on balance-sheet growth. Weighted NIM for the universe was {nim['all']:.2f}%, down {abs(nim_y['all']):.0f} bps yoy and {abs(nim_q['all']):.0f} bps qoq. "
       f"Public bank NIM held at {nim['pub']:.2f}% ({nim_q['pub']:+.0f} bps qoq), but private bank NIM fell {abs(nim_q['pvt']):.0f} bps qoq and {abs(nim_y['pvt']):.0f} bps yoy to {nim['pvt']:.2f}%, the lowest in our series. "
       "We read this as asset yields repricing down faster than deposit costs, with a richer term-deposit mix adding to the pressure.")
bullet(right, f"Other income broadly flat; cost-to-income at {ci:.1f}%",
       f"Other income of \u20b9{oi:,.0f}bn was broadly flat yoy ({oi_y:+.1f}%) and up {oi_q:.1f}% qoq, with public banks at {SUMV(16,4)*100:+.1f}% yoy and private banks at {SUMV(17,4)*100:+.1f}%. "
       f"Cost-to-income for the universe was {ci:.1f}%, {abs(ci_y):.0f} bps lower yoy but {ci_q:.0f} bps higher qoq. Pre-provision profit (approximate) was \u20b9{ppp:,.0f}bn, up {ppp_y:.1f}% yoy and {ppp_q:+.1f}% qoq.")
bullet(right, f"Provisions benign; profit growth accelerates to {pat_y:.0f}%",
       f"Provisions were {pp:.1f}% of PPP against {pp_q1:.1f}% in Q1FY27 and {pp_y:.1f}% a year ago. PAT of \u20b9{pat:,.0f}bn grew {pat_y:.1f}% yoy and {pat_q:.1f}% qoq ({SUMV(41,4)*100:.1f}% yoy for public and {SUMV(42,4)*100:.1f}% for private banks). "
       "The public bank qoq print is flattered by a weak Q1FY27 for Bank of Baroda (PAT of \u20b912.8bn against \u20b965.3bn in Q2FY27).")
bullet(right, "Asset quality at its best in our ten-quarter series",
       f"GNPA fell to {g['all']:.2f}% ({abs(gq):.0f} bps qoq, {abs(gy):.0f} bps yoy) \u2013 {g['pub']:.2f}% for public and {g['pvt']:.2f}% for private banks \u2013 and NNPA to {n['all']:.2f}%. Provision coverage was {pcr:.1f}%. "
       f"The annualised gross slippage ratio eased to {sl:.2f}% from {L('slip_ratio','All banks',-2):.2f}% in Q1FY27, with absolute slippages of \u20b9{slabs[-1]:,.0f}bn (\u20b9{slabs[-2]:,.0f}bn in Q1) against recoveries, upgrades and write-offs of \u20b9{red[-1]:,.0f}bn. "
       f"The stock of gross NPAs in our universe is \u20b9{ga[-1]/1000:.2f}tn, {abs(ga[-1]/ga[-5]-1)*100:.0f}% lower than a year ago.")
vtop = vup[:3]
bullet(right, "Positive outlook; valuations leave room in select names",
       "Double-digit credit growth with benign credit costs should keep sector earnings growing, while CASA dilution and private bank NIM compression cap upside to return ratios. "
       f"Among the seven banks in our active coverage, implied upside is highest for {vtop[0][0]} ({vtop[0][1]:.0f}%), {vtop[1][0]} ({vtop[1][1]:.0f}%) and {vtop[2][0]} ({vtop[2][1]:.0f}%). "
       f"Exhibits cover all {NB} banks, except where a data gap is noted at the end of this report.")
# ------------------------------------------------ exhibits
EX = [
 ("Trend in advances growth (% yoy)", "e01_adv_trend"), ("Q2FY27 advances growth (% yoy)", "e02_adv_bank"),
 ("Trend in deposit growth (% yoy)", "e03_dep_trend"), ("Q2FY27 deposit growth (% yoy)", "e04_dep_bank"),
 ("Trend in CASA ratio (%)", "e05_casa"), ("Change in CASA ratio (qoq bps)", "e06_casa_chg"),
 ("Trend in CD ratio (%)", "e07_cd"), ("Change in CD ratio (qoq bps)", "e08_cd_chg"),
 ("Trend in asset growth (% yoy)", "e09_assets"), ("Trend in RWA (% of assets)", "e10_rwa"),
 ("Trend in NII growth (% yoy)", "e11_nii"), ("Trend in NIM (weighted, %)", "e12_nim"),
 ("Trend in other income growth (% yoy)", "e13_oi"), ("Trend in cost-to-income ratio (%)", "e14_ci"),
 ("Trend in provisions as a percent of PPP", "e15_provppp"), ("Trend in PPP growth (% yoy)", "e16_ppp"),
 ("Trend in PAT growth (% yoy)", "e28_pat"), ("PCR \u2013 public sector banks (Q2FY27, %)", "e17_pcr_pub"),
 ("PCR \u2013 private sector banks (Q2FY27, %)", "e18_pcr_pvt"), ("Provisions as a percent of assets (annualised, %)", "e34_prov_assets"),
 ("Trend in gross slippage ratio (annualised, %)", "e19_slipratio"),
 ("Quarterly trend in absolute slippages (\u20b9 bn)", "e20_slip_abs"), ("Quarterly trend in absolute slippages, ex-SBI (\u20b9 bn)", "e21_slip_exsbi"),
 ("Quarterly trend in reductions: recoveries, upgrades, write-offs (\u20b9 bn)", "e22_red"), ("Quarterly trend in reductions, ex-SBI (\u20b9 bn)", "e23_red_exsbi"),
 ("Trend in gross NPA ratio (%)", "e24_gnpa"), ("Trend in gross NPAs (\u20b9 bn)", "e26_gnpa_abs"),
 ("Trend in net NPA ratio (%)", "e25_nnpa"), ("Trend in provision coverage ratio (%)", "e27_pcr"),
 ("P/ABV vs RoAE FY27E \u2013 private banks", "e29_val_pvt"), ("P/ABV vs RoAE FY27E \u2013 public banks", "e30_val_pub"),
 ("P/ABV vs RoAE, FY24A–FY28E – private banks", "e31_pabv_roe_pvt"), ("P/ABV vs RoAE, FY24A–FY28E – public banks", "e32_pabv_roe_pub"),
 ("RoAE, FY24A–FY28E – private vs public banks (%)", "e33_roe_seg"),
]
EXN = {t[1]: i + 1 for i, t in enumerate(EX)}
sections = [
 ("Credit growth accelerates; deposits catch up but CASA dilutes",
  f"Advances growth rose for the fifth consecutive quarter to {adv['All banks']:.1f}% yoy, with private banks overtaking public banks ({adv['Private']:.1f}% vs {adv['Public']:.1f}%). Deposits grew {dep['All banks']:.1f}% yoy; {sn(dg[0][0])}, {sn(dg[1][0])} and {sn(dg[2][0])} grew deposits fastest, "
  f"while {sn(dg[-1][0])} ({dg[-1][1]:.0f}%) was the slowest. The CD ratio of {cd:.1f}% is the highest in our ten-quarter series, led by private banks ({L('cd','Private'):.1f}%), and the CASA ratio of {casa:.1f}% is the lowest. "
  f"RWA as a proportion of assets fell {abs(L('rwa')-L('rwa','All banks',-2)):.1f} pp qoq to {L('rwa'):.1f}% for the {M['rwa_n']['All banks']} banks with RWA disclosed in all quarters.",
  ["e01_adv_trend", "e02_adv_bank", "e03_dep_trend", "e04_dep_bank", "e05_casa", "e06_casa_chg", "e07_cd", "e08_cd_chg", "e09_assets", "e10_rwa"]),
 ("NII growth is robust, but margins compress",
  f"NII growth for the universe has risen from {M['nii']['All banks'][0]*100:.1f}% yoy in Q1FY26 to {M['nii']['All banks'][-1]*100:.1f}% as balance-sheet growth outpaced margin pressure. Weighted NIM is down from {M['nim']['All banks'][0]:.2f}% in Q1FY25 to {L('nim'):.2f}%, "
  f"with private banks down {M['nim']['Private'][0]-M['nim']['Private'][-1]:.2f} pp over the period while public banks have been stable at about {L('nim','Public'):.1f}% since Q1FY26.",
  ["e11_nii", "e12_nim"]),
 ("Other income broadly flat; costs contained",
  f"Other income growth was {M['oi']['All banks'][-1]*100:+.1f}% yoy, after two quarters of decline, as treasury and fee gains were offset by a high base. Cost-to-income of {ci:.1f}% is {abs(ci_y):.0f} bps lower than a year ago. "
  "Q1FY26 is inflated by a one-off at HDFC Bank (other income of \u20b9217bn against \u20b9130\u2013145bn in adjacent quarters), which depresses the Q1FY27 yoy print for private banks.",
  ["e13_oi", "e14_ci"]),
 ("Provisions remain benign; PPP and PAT growth pick up",
  f"Provisions were {pp:.1f}% of PPP, against {pp_y:.1f}% a year ago, and private banks were at {L('prov_ppp','Private'):.1f}%, the lowest in the series. PPP growth of {M['ppp_yoy']['All banks'][-1]*100:.1f}% yoy (approximate, based on rounded cost-to-income ratios) and a lower credit charge lifted PAT growth to {M['pat']['All banks'][-1]*100:.1f}% yoy. "
  f"Provision coverage was {pcr:.1f}% for the universe ({L('pcr','Public'):.1f}% public, {L('pcr','Private'):.1f}% private). "
  f"Provisions were {PA['Public'][-1]:.2f}% of assets (annualised) for public banks and {PA['Private'][-1]:.2f}% for private banks in Q2FY27, from {PA['Public'][0]:.2f}% and {PA['Private'][0]:.2f}% in Q1FY25; the private-bank spike to {max(PA['Private']):.2f}% in Q1FY26 came from HDFC Bank (₹144bn) and Axis Bank (₹39bn).",
  ["e15_provppp", "e16_ppp", "e28_pat", "e17_pcr_pub", "e18_pcr_pvt", "e34_prov_assets"]),
 ("Asset quality improved further",
  f"The annualised slippage ratio of {sl:.2f}% is the lowest in the series, and absolute slippages of \u20b9{slabs[-1]:,.0f}bn were {abs(slabs[-1]/slabs[-2]-1)*100:.0f}% lower qoq. Reductions (recoveries, upgrades and write-offs) were \u20b9{red[-1]:,.0f}bn, "
  f"well above slippages. Excluding SBI, slippages were \u20b9{M['slip_exsbi']['All banks'][-1]:,.0f}bn. Net slippages cannot be shown on a recoveries-only basis because banks do not uniformly split reductions between recoveries, upgrades and write-offs.",
  ["e19_slipratio", "e20_slip_abs", "e21_slip_exsbi", "e22_red", "e23_red_exsbi"]),
 ("Gross and net NPAs continue to decline",
  f"Gross NPA ratio for the continuous-history universe fell to {L('gnpa'):.2f}% ({L('gnpa','Public'):.2f}% public, {L('gnpa','Private'):.2f}% private), from {M['gnpa']['All banks'][0]:.2f}% in Q1FY25, and the NNPA ratio to {L('nnpa'):.2f}%. "
  f"Gross NPAs have fallen from \u20b9{ga[0]/1000:.2f}tn to \u20b9{ga[-1]/1000:.2f}tn over ten quarters despite {adv['All banks']:.0f}% loan growth.",
  ["e24_gnpa", "e26_gnpa_abs", "e25_nnpa", "e27_pcr"]),
]
VNOTE = f"P/ABV = FY-end closing price / ABV (CMP of 2 December 2026 for FY27E-FY28E); simple average of {CNT['Private']} private and {CNT['Public']} public banks"
NOTES = {"e10_rwa": f"{M['rwa_n']['All banks']} banks with RWA in all quarters", "e16_ppp": "PPP approximated from rounded cost-to-income", "e14_ci": "derived from NII, other income and PPP",
         "e12_nim": "annualised NII / interest-earning assets", "e19_slipratio": "slippages x4 / prior-quarter gross advances",
         "e34_prov_assets": "Q1FY26 private spike is HDFC Bank and Axis Bank",
         "e31_pabv_roe_pvt": VNOTE, "e32_pabv_roe_pub": VNOTE, "e33_roe_seg": f"simple average of {CNT['Private']} private and {CNT['Public']} public banks"}
def exhibit_pair(keys, first=False):
    keys = (list(keys) + [None, None])[:2]
    t = d.add_table(rows=1, cols=2); noborders(t); cellmargins(t, 20, 20, 30, 30); fixed(t, [3.7, 3.7])
    trPr = t.rows[0]._tr.get_or_add_trPr(); trPr.append(OxmlElement("w:cantSplit"))
    for cell, k in zip(t.rows[0].cells, keys):
        if k is None: continue
        title = [e[0] for e in EX if e[1] == k][0]
        cp = para(cell, f"Exhibit {EXN[k]}: {title}", 8, True, space_after=1, first=True); cp.paragraph_format.keep_with_next = True
        p = cell.add_paragraph(); p.add_run().add_picture(os.path.join(IMG, k + ".png"), width=Inches(3.45)); p.paragraph_format.space_after = Pt(0)
        sp_ = para(cell, "Source: Company, Sunidhi Research" + ("; " + NOTES[k] if k in NOTES else ""), 6.5, italic=True, space_after=4)
        if first:
            p.paragraph_format.keep_with_next = True; sp_.paragraph_format.keep_with_next = True
d.add_page_break()
for t_, txt, keys in sections:
    hp_ = para(d, t_, 10, True, BLK, space_after=1, space_before=4); hp_.paragraph_format.keep_with_next = True
    if t_.startswith("Other income broadly"): hp_.paragraph_format.page_break_before = True
    pp_ = para(d, txt, 8.5, space_after=3); pp_.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY; pp_.paragraph_format.keep_with_next = True
    for j in range(0, len(keys), 2): exhibit_pair(keys[j:j + 2], first=(j == 0))
# valuation
para(d, "Valuation: banks with good return ratios still trade at a discount", 10, True, BLK, space_after=1, space_before=4).paragraph_format.keep_with_next = True
hi = sorted([x for x in VAL if isinstance(x["roe27"], (int, float)) and x["roe27"] > 0.14 and isinstance(x["pabv27"], (int, float)) and x["pabv27"] < 1.6], key=lambda x: -x["roe27"])
pv_ = para(d, "On our FY27E estimates, " + ", ".join(f"{x['name']} ({x['roe27']*100:.0f}% RoAE, {x['pabv27']:.1f}x P/ABV)" for x in hi[:5]) +
     " combine a mid-teens return ratio with a P/ABV below 1.6x, while the large private franchises trade at 2.0\u20133.4x. The valuation summary lists estimates for all banks in this review; target prices are given only for the seven banks in our active coverage, and the others are Not Rated (NR).", 8.5, space_after=3)
pv_.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY; pv_.paragraph_format.keep_with_next = True
exhibit_pair(["e29_val_pvt", "e30_val_pub"], first=True)
exhibit_pair(["e31_pabv_roe_pvt", "e32_pabv_roe_pub"], first=True)
exhibit_pair(["e33_roe_seg"], first=True)
_pv, _rv = RES3["Private"]; _bv, _rb = RES3["Public"]
pm_ = para(d, f"Private-bank multiples have stayed range-bound while public-bank multiples have de-rated. On each year's closing price, the average P/ABV of private banks was {_pv[0]:.1f}x in FY24A and {_pv[2]:.1f}x in FY26A, and is {_pv[3]:.1f}x on FY27E at current prices; "
     f"public banks fell from {_bv[0]:.1f}x in FY24A to {_bv[1]:.1f}x in FY25A and are at {_bv[3]:.2f}x on FY27E. Average RoAE for public banks is above private banks in every year from FY24A to FY28E ({_rb[3]:.1f}% vs {_rv[3]:.1f}% in FY27E), so the {_pv[3]-_bv[3]:.1f}x P/ABV discount of public banks is not explained by returns.", 8.5, space_after=3)
pm_.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
tv = VAL
nx = len(EX) + 1
_c35 = para(d, f"Exhibit {nx}: Valuation summary", 8, True, space_after=1); _c35.paragraph_format.keep_with_next = True; _c35.paragraph_format.page_break_before = True
hdr = ["", "CMP (\u20b9)", "Target (\u20b9)", "Upside", "ABV FY27E", "ABV FY28E", "P/ABV FY27E", "P/ABV FY28E", "RoAA FY27E", "RoAA FY28E", "RoAE FY27E", "RoAE FY28E"]
t = d.add_table(rows=1, cols=len(hdr)); borders(t, 2, "999999"); cellmargins(t, 10, 10, 20, 20)
for j, hh in enumerate(hdr):
    c = t.rows[0].cells[j]; shade(c, BEIGE); p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0); r = p.add_run(hh); r.bold = True; r.font.size = Pt(6.5); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
def addrow(label, x=None):
    row = t.add_row().cells
    if x is None:
        row[0].merge(row[-1]); p = row[0].paragraphs[0]; p.paragraph_format.space_after = Pt(0); r = p.add_run(label); r.bold = True; r.font.size = Pt(7); shade(row[0], "EDE8E1"); return
    fm = lambda y, k: (f"{y:,.0f}" if y >= 100 else f"{y:,.1f}")
    na = lambda k, f: f(x[k]) if isinstance(x[k], (int, float)) else "NA"
    vals = [label, fm(x["cmp"], 0), (fm(x["tp"], 0) if x["tp"] else "NR"), (f"{(x['tp']/x['cmp']-1)*100:.0f}%" if x["tp"] else "–"), f"{x['abv27']:,.1f}", na("abv28", lambda y: f"{y:,.1f}"), f"{x['pabv27']:.1f}", na("pabv28", lambda y: f"{y:.1f}"),
            f"{x['roa27']*100:.1f}%", na("roa28", lambda y: f"{y*100:.1f}%"), f"{x['roe27']*100:.1f}%", na("roe28", lambda y: f"{y*100:.1f}%")]
    for j, s_ in enumerate(vals):
        p = row[j].paragraphs[0]; p.paragraph_format.space_after = Pt(0); p.paragraph_format.space_before = Pt(0); r = p.add_run(s_); r.font.size = Pt(6.5); r.bold = (j == 0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
for seg, lab in (("Private", "Private sector"), ("Public", "Public sector")):
    addrow(lab)
    for x in tv:
        if x["seg"] == seg and all(isinstance(x[k], (int, float)) for k in ("abv27", "pabv27", "roa27", "roe27")): addrow(x["name"].replace(" Ltd.", ""), x)
fixed(t, [1.25] + [0.57] * 11)
para(d, "Source: Company, Sunidhi Research. CMP as per our valuation file (2 December 2026); target prices are as per our latest quarterly result update on each bank, and upside is on the CMP shown. NR = Not Rated (not in active coverage). AU Bank CMP and estimates, and IDFC First Bank estimates, are from the bank models. ABV = adjusted book value per share; RoAA/RoAE on average balances.", 6.5, italic=True, space_after=2, space_before=2)
para(d, f"Note: Exhibits are built from the quarterly results of the banks in our review workbook. The front-page table and growth exhibits cover all {NB} banks ({NPU} public, {NPV} private). "
     f"Where a bank lacks a figure for any quarter from Q1FY25 it is left out of that series: RWA uses {M['rwa_n']['All banks']} banks (Kotak Mahindra Bank and IDFC First Bank excluded), and the slippage and reduction series use {len(M['red_banks'])} banks (IDFC First Bank excluded). "
     "IDBI Bank, Indian Overseas Bank, UCO Bank, Punjab & Sind Bank, IndusInd Bank and Yes Bank are not covered in this edition. AU Small Finance Bank is treated as a private sector bank; its interest-earning assets are implied from reported NIM, and its FY25 base is after the Fincare merger. IDFC First Bank's quarterly advances include credit substitutes.", 6.5, italic=True)
out = r"D:\AI Work\Result Review\Q2FY27 Banking Review_Sunidhi02122026.docx"
d.save(out); print("saved", out, len(EX) + 1, "exhibits")
