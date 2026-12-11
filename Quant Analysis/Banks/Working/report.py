"""Write the detailed Word report from the scorecard and back-test workbooks.
usage: report.py <scratch dir>"""
import datetime as dt, os, sys
import openpyxl, matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FOLDER = r"D:\AI Work\Quant Analysis\Banks"
OUT = FOLDER + r"\Bank Quant Analysis - Detailed Report.docx"
IMG = sys.argv[1]
os.makedirs(IMG, exist_ok=True)

m = openpyxl.load_workbook(FOLDER + r"\Bank Quant Model.xlsx", data_only=True)
if str(m["Dashboard"]["C4"].value).startswith("CMP"):  # live price column, not part of the report tables
    m["Dashboard"].delete_cols(3)
b = openpyxl.load_workbook(FOLDER + r"\Bank Quant Backtest.xlsx", data_only=True)

def table_rows(ws, head_row, n, cols):
    head = [ws.cell(head_row, c).value for c in range(1, cols + 1)]
    return [dict(zip(head, [ws.cell(r, c).value for c in range(1, cols + 1)]))
            for r in range(head_row + 1, head_row + 1 + n)]
N = 30
dash = table_rows(m["Dashboard"], 4, N, 18)
metrics = table_rows(m["Metrics"], 4, N, 19)
zrows = table_rows(m["Scores"], 4, N, 24)
weights = [[m["Weights"].cell(r, c).value for c in range(1, 7)] for r in range(5, 10)]
peer_mode, cap = m["Weights"]["B12"].value, m["Weights"]["B13"].value
slope, icpt, r2 = (m["Valuation Fit"][f"J{i}"].value for i in (4, 5, 6))
NAMES = [k for k in metrics[0] if k not in ("Bank", "Group")]
PILLARS = ["Profitability", "Asset quality", "Growth", "Balance sheet", "Valuation"]

sm = b["Summary"]
summary = [[sm.cell(r, c).value for c in range(1, 11)] for r in range(6, 17)]
ew_total, ew_pa = sm["E17"].value, sm["G17"].value
by_year = [[sm.cell(r, c).value for c in range(1, 5)] for r in range(21, 32)]
mo = [[c for c in row] for row in b["Monthly"].iter_rows(min_row=5, values_only=True) if row[0]]
panel = [row for row in b["Panel"].iter_rows(min_row=5, values_only=True) if row[0]]
end = mo[-1][0]
default = summary[0]
assert default[0] == "Default" and by_year[0][0] == "Default"

pct = lambda v, d=1: "-" if not isinstance(v, (int, float)) else f"{v*100:.{d}f}%"
num = lambda v, d=2: "-" if not isinstance(v, (int, float)) else f"{v:.{d}f}"

# ---------- charts ----------
NAVY, GREEN, RED, GREY = "#1F3864", "#548235", "#C00000", "#8C8C8C"
plt.rcParams.update({"font.family": "Arial", "font.size": 9, "axes.spines.top": False,
                     "axes.spines.right": False})
def save(name):
    p = os.path.join(IMG, name)
    plt.tight_layout()
    plt.savefig(p, dpi=200)
    plt.close()
    return p

plt.figure(figsize=(6.5, 6.6))
plt.barh([d["Bank"] for d in dash][::-1], [d["Composite"] for d in dash][::-1],
         color=[GREEN if d["Composite"] >= 0 else RED for d in dash][::-1])
plt.axvline(0, color="black", lw=0.8)
plt.xlabel("Composite score (0 = peer average)")
c_rank = save("rank.png")

plt.figure(figsize=(6.5, 4.4))
cols = {"Private": NAVY, "PSU": "#C55A11", "SFB": GREEN}
xs = [r["RoE FY27E"] * 100 for r in metrics]
for g, col in cols.items():
    plt.scatter([r["RoE FY27E"] * 100 for r in metrics if r["Group"] == g],
                [r["P/ABV FY27E"] for r in metrics if r["Group"] == g], color=col, label=g, s=22)
plt.plot([min(xs), max(xs)], [icpt + slope * min(xs) / 100, icpt + slope * max(xs) / 100],
         color=GREY, label="Fitted line")
for r in metrics:
    if r["P/ABV FY27E"] > 1.9 or r["RoE FY27E"] > 0.17 or r["RoE FY27E"] < 0.07:
        plt.annotate(r["Bank"].replace(" Small Finance Bank", " SFB").replace(" Bank", ""),
                     (r["RoE FY27E"] * 100, r["P/ABV FY27E"]), fontsize=7,
                     xytext=(3, 2), textcoords="offset points")
plt.xlabel("RoE FY27E (%)")
plt.ylabel("P/ABV FY27E (x)")
plt.legend(frameon=False)
c_fit = save("fit.png")

plt.figure(figsize=(6.5, 3.4))
dates = [dt.datetime(2024, 6, 30)] + [r[0] for r in mo]
for idx, lab, col in ((6, "Top 6", GREEN), (7, "Bottom 6", RED), (2, "All 30", GREY)):
    plt.plot(dates, [0] + [r[idx] * 100 for r in mo], label=lab, color=col, lw=1.6)
for y in (2025, 2026):
    plt.axvline(dt.datetime(y, 6, 30), color="black", lw=0.6, ls=":")
plt.axhline(0, color="black", lw=0.6)
plt.ylabel("Cumulative total return (%)")
plt.legend(frameon=False)
c_cum = save("cum.png")

plt.figure(figsize=(6.5, 3.6))
plt.barh([s[0] for s in summary][::-1], [s[1] for s in summary][::-1],
         color=[GREEN if s[1] >= 0 else RED for s in summary][::-1])
plt.axvline(0, color="black", lw=0.8)
plt.xlabel("Mean monthly IC")
c_ic = save("ic.png")

# ---------- document ----------
doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.left_margin = sec.right_margin = Cm(2)
sec.top_margin = sec.bottom_margin = Cm(1.9)
st = doc.styles
st["Normal"].font.name, st["Normal"].font.size = "Calibri", Pt(11)
st["Normal"].paragraph_format.space_after = Pt(6)
for name, size in (("Title", 22), ("Heading 1", 15), ("Heading 2", 12)):
    s = st[name]
    s.font.name, s.font.size, s.font.color.rgb = "Calibri", Pt(size), RGBColor(0x1F, 0x38, 0x64)
    rf = s.element.rPr.rFonts
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), "Calibri")
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        rf.attrib.pop(qn(a), None)

fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
fld = OxmlElement("w:fldSimple")
fld.set(qn("w:instr"), "PAGE")
fp._p.append(fld)

H = lambda t, l=1: doc.add_heading(t, l)
P = doc.add_paragraph
def bullets(items, style="List Bullet"):
    for i in items:
        doc.add_paragraph(i, style=style)

def shade(cell, fill):
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(sh)

def table(head, rows, widths, size=9, left=1):
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for i, row in enumerate([head] + rows):
        cells = t.rows[0].cells if i == 0 else t.add_row().cells
        for j, v in enumerate(row):
            c = cells[j]
            c.width = Cm(widths[j])
            c.text = str(v)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = 0
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < left else WD_ALIGN_PARAGRAPH.CENTER
            r = p.runs[0]
            r.font.size = Pt(size)
            if i == 0:
                r.font.bold, r.font.color.rgb = True, RGBColor(255, 255, 255)
                shade(c, "1F3864")
            elif i % 2 == 0:
                shade(c, "EEF2F8")
    for j, w in enumerate(widths):
        t._tbl.tblGrid.findall(qn("w:gridCol"))[j].set(qn("w:w"), str(int(w * 567)))
    hdr = OxmlElement("w:tblHeader")
    t.rows[0]._tr.get_or_add_trPr().append(hdr)
    for row in t.rows:
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    P().paragraph_format.space_after = 0
    return t

def figure(path, caption):
    doc.add_picture(path, width=Cm(16.5))
    doc.paragraphs[-1].paragraph_format.keep_with_next = True
    c = P().add_run(caption)
    c.italic, c.font.size = True, Pt(9)

doc.add_paragraph("Quantitative Analysis of Indian Banks", style="Title")
P(f"Scorecard method, current ranking and back-test | {N} banks | Prices to {end:%d %B %Y}")

H("1. Summary")
P("The scorecard ranks 30 listed banks on 17 measures grouped into five pillars: profitability, asset "
  "quality, growth, balance sheet and valuation. It is a screening tool that shows where to look first. "
  "It is not a rating, a target price or a recommendation.")
top = ", ".join(d["Bank"] for d in dash[:5])
bullets([
    f"Top five on current weights: {top}.",
    f"Back-test, July 2024 to {end:%d %B %Y}: the six highest-scored banks returned {pct(default[6])} a year, "
    f"the six lowest {pct(default[7])} and all 30 banks equally weighted {pct(ew_pa)}.",
    f"The statistical support is weak. The mean monthly information coefficient is {num(default[1],3)} "
    f"(t-statistic {num(default[2],1)}), based on only three score dates.",
    "Asset quality and balance sheet strength were the most useful pillars. Growth ranked banks the wrong way."])

H("2. What the exercise does")
P("Quantitative analysis uses numbers and fixed rules in place of case-by-case judgement. Every bank is "
  "measured on the same items, each item is converted to a common scale, and the scales are combined with "
  "stated weights. The result can be repeated and checked. It cannot judge management, governance, "
  "regulatory events or anything else that is not in the numbers.")
P("The work has two parts:")
bullets(["The scorecard ranks banks today using reported figures and our estimates.",
         "The back-test asks whether the same kind of ranking, built only from information available at the "
         "time, was followed by better share price returns."], "List Number")

H("3. Data")
table(["Item", "Source", "Used in"], [
    ["Financial ratios, FY24A to FY28E", "Valuation file, Banks tab (our estimates)", "Both"],
    ["Current market price", "Snapshot from the valuation file when the scorecard was built", "Scorecard"],
    ["Daily closing prices", "Public market data; adjusted for splits and dividends", "Back-test"],
], [5.0, 8.5, 3.0], left=3)
P("The 30 banks are 17 private banks (AU Small Finance Bank is shown with them), 9 public sector banks "
  "and 4 small finance banks.")

H("4. The 17 measures")
define = {
 "RoA FY27E": ("Profit after tax / average assets", "FY27 estimate"),
 "RoE FY27E": ("Profit after tax / average equity", "FY27 estimate"),
 "NIM FY27E": ("Net interest margin", "FY27 estimate"),
 "Cost/Income FY27E": ("Operating cost / total net income", "FY27 estimate"),
 "GNPA FY26A": ("Gross non-performing assets / gross advances", "FY26 actual"),
 "NNPA FY26A": ("Net non-performing assets / net advances", "FY26 actual"),
 "Credit cost FY27E": ("Provisions for bad loans relative to the loan book", "FY27 estimate"),
 "GNPA fall FY24-26": ("GNPA in FY24 less GNPA in FY26", "Two-year change"),
 "Advances CAGR FY26-28E": ("Compound annual growth in net advances", "FY26A to FY28E"),
 "Deposits CAGR FY26-28E": ("Compound annual growth in deposits", "FY26A to FY28E"),
 "PAT CAGR FY26-28E": ("Compound annual growth in profit after tax", "FY26A to FY28E"),
 "CASA FY26A": ("Current and savings deposits / total deposits", "FY26 actual"),
 "CD ratio FY26A": ("Net advances / deposits", "FY26 actual"),
 "Tier 1 FY26A": ("Tier 1 capital ratio", "FY26 actual"),
 "P/ABV FY27E": ("Price / adjusted book value per share", "Price over FY27 estimate"),
 "P/E FY27E": ("Price / earnings per share", "Price over FY27 estimate"),
 "P/ABV gap to RoE fit": ("Actual P/ABV against the P/ABV its RoE implies (section 6)", "FY27 estimate")}
LOWER = {"Cost/Income FY27E", "GNPA FY26A", "NNPA FY26A", "Credit cost FY27E", "CD ratio FY26A",
         "P/ABV FY27E", "P/E FY27E", "P/ABV gap to RoE fit"}
pillar_of = {n: PILLARS[0 if i < 4 else 1 if i < 8 else 2 if i < 11 else 3 if i < 14 else 4]
             for i, n in enumerate(NAMES)}
table(["Pillar", "Measure", "Definition", "Period", "Better"],
      [[pillar_of[n], n, *define[n], "Lower" if n in LOWER else "Higher"] for n in NAMES],
      [2.8, 3.8, 5.4, 3.2, 1.5], size=8.5, left=3)

H("5. How a score is built")
H("Step 1: put every measure on one scale", 2)
P("z = (bank's value - peer average) / peer standard deviation")
P("The sign is reversed where a lower value is better, so a positive z is always good. Each z is limited "
  f"to +/-{cap} so that one extreme figure cannot dominate. The peer set is currently '{peer_mode}'; the "
  "alternative compares each bank only with its own group.")
H("Step 2: pillar score", 2)
P("The pillar score is the simple average of the z-scores available within it. A measure that has no "
  "meaning, such as profit growth from a loss, is left out and is not counted as zero.")
H("Step 3: composite score", 2)
P("The composite is the weighted average of the five pillar scores.")
table(["Pillar", "In use", "Balanced", "Quality", "Value", "Growth tilt"],
      [[w[0]] + [f"{v:.0f}" for v in w[1:]] for w in weights], [4.5, 2.4, 2.4, 2.4, 2.4, 2.4])
H("Worked example", 2)
lead = dash[0]
mm = next(r for r in metrics if r["Bank"] == lead["Bank"])
zz = next(r for r in zrows if r["Bank"] == lead["Bank"])
vals = [r["RoA FY27E"] for r in metrics]
mean = sum(vals) / len(vals)
sd = (sum((v - mean) ** 2 for v in vals) / (len(vals) - 1)) ** 0.5
if peer_mode == "All banks":
    P(f"{lead['Bank']} ranks first. Its FY27E RoA is {pct(mm['RoA FY27E'],2)} against a 30-bank average of "
      f"{pct(mean,2)} and a standard deviation of {pct(sd,2)}. The z-score is ({pct(mm['RoA FY27E'],2)} - "
      f"{pct(mean,2)}) / {pct(sd,2)} = {num(zz['RoA FY27E (z)'])}.")
P("Its five pillar scores combine as follows.")
tw = sum(w[1] for w in weights)
table(["Pillar", "Pillar score", "Weight", "Contribution"],
      [[w[0], num(lead[w[0]]), f"{w[1]:.0f}%", num(lead[w[0]] * w[1] / tw, 3)] for w in weights]
      + [["Composite", "", "100%", num(lead["Composite"], 3)]], [4.5, 3.0, 2.5, 3.0])
P("A score of 0 is the peer average. +1 means one standard deviation better than average.")

H("6. Price to book against return on equity")
P("A bank that earns a higher return on equity would normally trade at a higher multiple of book value. "
  "A straight line is fitted across the 30 banks:")
P(f"Fitted P/ABV = {icpt:.2f} + {slope:.2f} x RoE")
P("The gap between a bank's actual multiple and the fitted one is used as the third valuation measure. "
  f"R-squared is {r2:.2f}, so RoE explains only about {r2*100:.0f}% of the differences in P/ABV. "
  "The gap should be read as one signal among several and not as a fair value estimate.")
figure(c_fit, "Chart 1: P/ABV against RoE, FY27E")

H("7. Current ranking")
table(["Rank", "Bank", "Score", "Profit-ability", "Asset quality", "Growth", "Balance sheet", "Valua-tion", "Profile"],
      [[d["Rank"], d["Bank"], num(d["Composite"]), *[num(d[p]) for p in PILLARS], d["Profile"]] for d in dash],
      [1.0, 4.3, 1.2, 1.4, 1.35, 1.35, 1.35, 1.35, 3.7], size=8, left=2)
P("Profile combines two readings. 'Strong' means the four non-valuation pillars average zero or better; "
  "'cheap' means the valuation pillar is zero or better.")
figure(c_rank, "Chart 2: composite score by bank")
H("Does the ranking depend on the weights?", 2)
P("The table shows each bank's rank under the four preset weightings. A bank that stays near the top under "
  "all of them is a firmer result than one that depends on a single choice.")
table(["Bank", "In use", "Balanced", "Quality", "Value", "Growth tilt"],
      [[d["Bank"], d["Rank"], d["Balanced rank"], d["Quality rank"], d["Value rank"], d["Growth rank"]] for d in dash],
      [5.5, 2.0, 2.0, 2.0, 2.0, 2.0], size=8.5)
flags = [f"{d['Bank']}: {d['Flags']}" for d in dash if d["Flags"]]
if flags:
    P("Flags raised by the scorecard: " + "; ".join(flags) + ". 'PAT CAGR n.m.' means profit growth is not "
      "meaningful because the starting year was a loss.")

H("8. Back-test design")
bullets([
    "Score dates: 30 June 2024, 30 June 2025 and 30 June 2026, using FY24, FY25 and FY26 actuals, which "
    "had been published by then, and the share price on the date.",
    "Holding period: twelve months from each date. The latest period is still running.",
    "Return: total return including dividends, measured monthly.",
    "Portfolios: the six highest-scored banks, the six lowest and all 30, each equally weighted and reset monthly.",
    "Information coefficient (IC): the rank correlation each month between score and return. Zero means no link."])
P("The back-test is not a replay of the live scorecard. Estimates as they stood in the past are not "
  "available, so it uses the nearest actual figure:")
table(["Live scorecard", "Back-test"], [
    ["FY27E RoA, RoE, NIM, cost/income, credit cost", "Latest actual year"],
    ["Forecast growth, FY26A to FY28E", "Growth in the latest actual year"],
    ["GNPA change over two years", "One-year change; not available at the 2024 date"],
    ["P/ABV and P/E on FY27 estimates", "Price on the date over latest actual book value and earnings"],
], [8.0, 8.5], left=2)

H("9. Back-test results")
table(["Score tested", "Mean IC", "t-stat", "Months IC > 0", "Top 6 p.a.", "Bottom 6 p.a.", "Spread p.a.", "Top 6 less all 30 p.a."],
      [[s[0], num(s[1], 3), num(s[2], 1), pct(s[3], 0), pct(s[6]), pct(s[7]), pct(s[8]), pct(s[9])] for s in summary],
      [4.0, 1.6, 1.3, 1.7, 1.8, 1.9, 1.8, 2.4], size=8.5)
P(f"The first six rows are weightings of the full score; the last five test one pillar alone. All 30 banks "
  f"equally weighted returned {pct(ew_total)} in total, or {pct(ew_pa)} a year.")
figure(c_cum, f"Chart 3: cumulative return on current default weights. Dotted lines mark new score dates.")
figure(c_ic, "Chart 4: mean monthly IC by score tested")
H("By holding year", 2)
P("Return of the top six less the bottom six in each period, not annualised.")
table(["Score tested", "From Jul-2024", "From Jul-2025", "From Jul-2026 (part)"],
      [[r[0], pct(r[1]), pct(r[2]), pct(r[3])] for r in by_year], [6.0, 3.3, 3.3, 3.9])
H("Banks picked at each date (default weights)", 2)
first = {}
for row in panel:
    when = row[0]
    key = 2024 if when <= dt.datetime(2025, 6, 30) else 2025 if when <= dt.datetime(2026, 6, 30) else 2026
    month = first.setdefault(key, when)
rank = lambda y: sorted((r for r in panel if r[0] == first[y]), key=lambda r: -r[4])
table(["Score date", "Top six", "Bottom six"],
      [[f"30 June {y}", "\n".join(r[1] for r in rank(y)[:6]), "\n".join(r[1] for r in rank(y)[-6:])]
       for y in (2024, 2025, 2026)], [3.0, 6.7, 6.7], size=9, left=3)
H("Reading the results", 2)
bullets([
    "The default score was not consistent: the top six lagged in the first period and led in the next two.",
    "Comparing banks within their own group was steadier, with the top six ahead in all three periods.",
    "Asset quality and balance sheet strength gave positive spreads in all three periods.",
    "Growth gave a negative spread in all three periods: faster growers did worse.",
    "Eleven versions were tested. The best of eleven will tend to look better than it really is, so these "
    "results alone do not justify changing the weights."])

H("10. Data checks")
bullets([
    "Karur Vysya Bank: FY24 and FY25 EPS and adjusted book value in the valuation file had not been restated "
    "for the 1:5 bonus. Both were divided by 1.2 in the valuation file. The bank's own model has not been changed.",
    "Share bases: implied share counts were compared across years to find splits and bonuses.",
    "Prices: daily moves above 22% were screened. The only one was IndusInd Bank on 11 March 2025, "
    "which was left in as a real market move.",
    "Both workbooks were recalculated in Excel with no formula errors."])

H("11. Limitations")
bullets([
    "Short history: three score dates cover too little of a market cycle to prove anything.",
    "The t-statistic flatters, because each score is held for twelve months and the monthly readings are not independent.",
    "Hindsight in the bank list: the 30 banks are the ones covered today.",
    "Historical figures are as the models carry them now, including any later restatements.",
    "Trading costs, taxes and liquidity are ignored.",
    "The small finance bank group has only four names, so within-group scores for them are unreliable.",
    "The forward-looking measures are only as good as the estimates behind them.",
    "The score takes no account of management, governance, regulation or events after the data date."])

H("12. Using and refreshing the work")
table(["File", "What it holds"], [
    ["Bank Quant Model.xlsx", "Dashboard, Weights, Data, Metrics, Scores, Valuation Fit and Method tabs"],
    ["Bank Quant Backtest.xlsx", "Summary, Monthly and Panel tabs"],
    ["prices.csv", "Daily prices used in the back-test"],
    ["Working\\build.py, verify.py", "Rebuild and check the scorecard"],
    ["Working\\prices.py, backtest.py, verify_bt.py", "Download prices, rebuild and check the back-test"],
    ["Working\\restate_kvb.py", "One-off Karur Vysya correction; already applied, do not run again"],
    ["Working\\report.py", "Rebuild this report"],
], [6.8, 9.7], left=2)
bullets([
    "To try other views, change the yellow cells on the Weights tab.",
    "Prices update from the live stock cells on the Data tab.",
    "Rebuilding the scorecard replaces edited weights and prices, so note them first.",
    "Run the price download before the back-test when new months are needed."])

H("Appendix: the underlying figures")
def appendix(title, keys, fmts, labels):
    H(title, 2)
    table(["Bank"] + labels, [[r["Bank"]] + [f(r[k]) for k, f in zip(keys, fmts)] for r in metrics],
          [5.0] + [11.5 / len(keys)] * len(keys), size=8)
p1, p2, x1 = (lambda v: pct(v, 1)), (lambda v: pct(v, 2)), (lambda v: num(v, 2))
appendix("A. Profitability", NAMES[0:4], [p2, p1, p2, p1], ["RoA 27E", "RoE 27E", "NIM 27E", "Cost/Inc 27E"])
appendix("B. Asset quality", NAMES[4:8], [p2, p2, p2, p2], ["GNPA 26A", "NNPA 26A", "Credit cost 27E", "GNPA fall"])
appendix("C. Growth, FY26A to FY28E", NAMES[8:11], [p1, p1, p1], ["Advances", "Deposits", "PAT"])
appendix("D. Balance sheet, FY26A", NAMES[11:14], [p1, p1, p1], ["CASA", "CD ratio", "Tier 1"])
appendix("E. Valuation, FY27E", NAMES[14:17], [x1, lambda v: num(v, 1), lambda v: pct(v, 0)],
         ["P/ABV (x)", "P/E (x)", "Gap to fit"])
doc.save(OUT)
print("saved", OUT)
