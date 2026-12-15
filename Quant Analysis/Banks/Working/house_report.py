"""Client research report (same layout as the thematic reports) for the bank quant screen.
Reads the two workbooks; renders PDF twice so the contents page numbers are right."""
import os, re, sys, json, datetime as dt
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font as XF, PatternFill, Alignment
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
HOUSE = r"D:\AI Work\Misc Research Work\Sector Studies\Private Bank NIM and Treasury Analysis\Thematic Report\Working"
OUT = r"D:\AI Work\Quant Analysis\Banks" + "\\"
NAME = "Bank Quant Screen_Thematic Report_Sunidhi11122026"

# data: reuse the loading block of report.py
sys.argv = ["report.py", os.path.join(HERE, "charts")]
exec(open(os.path.join(HERE, "report.py"), encoding="utf-8").read().split("# ---------- charts")[0]
     .replace('OUT = FOLDER + r"\\Bank Quant Analysis - Detailed Report.docx"', ""))
PAGES = json.load(open(HERE + r"\pages.json")) if os.path.exists(HERE + r"\pages.json") else {}

# house layout helpers
RED, TAN, ORG, DARK, GREY, BROWN = "#E8736B", "#CDB09C", "#F2A65A", "#8B1E1E", "#8C8C8C", "#7A5C4A"
PAL = [RED, TAN, ORG, GREY, BROWN, DARK]
plt.rcParams.update({"font.family": "Calibri", "font.size": 8, "axes.spines.top": False,
                     "axes.spines.right": False, "axes.spines.left": False, "axes.grid": True,
                     "axes.grid.axis": "y", "grid.color": "#E5E5E5", "axes.axisbelow": True})
S, CH = HOUSE, os.path.join(HERE, "charts") + "\\"
exec(open(HOUSE + r"\helpers.py", encoding="utf-8").read())

def view(title, text, where=None):
    para(f"**{title}**", size=9.5, after=0, keep=True, where=where)
    para(text, size=9.5, after=3, where=where)

RATED = {"ICICI Bank": ("Outperform", 1795), "HDFC Bank": ("Outperform", 1012), "Axis Bank": ("Outperform", 1570),
         "Federal Bank": ("BUY", 397), "City Union Bank": ("BUY", 260), "South Indian Bank": ("BUY", 63),
         "State Bank of India": ("Outperform", 1257)}
data_ws = m["Data"]
CMP = {data_ws.cell(r, 1).value: data_ws.cell(r, 2).value for r in range(5, 35)}
DB = {d["Bank"]: d for d in dash}
S_ = {s[0]: s for s in summary}
YR = {y[0]: y for y in by_year}
dflt, grp = S_["Default"], S_["Default, within group"]
short = lambda n: (n.replace(" Small Finance Bank", " SFB").replace("State Bank of India", "SBI")
                   .replace("Mahindra Bank", "").replace(" Mercantile Bank", " Mercantile").replace(" Bank", "").strip())

# ================================================================ cover
cov = doc.add_table(rows=1, cols=2)
borders(cov, bottom="single")
cov.autofit = False
a, b_ = cov.rows[0].cells
a.paragraphs[0].add_run().add_picture(HOUSE + r"\logo.png", width=Cm(5.2))
rich(a.add_paragraph(), "Institutional Research", 13, "8B1E1E", True)
p = b_.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, "Banking Sector", 24, "8B1E1E", True)
p.paragraph_format.space_after = Pt(0)
p = b_.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, "Quant screen of 30 banks: balance sheet and asset quality have mattered more than growth", 12, "8B1E1E", True)
p = b_.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, "Thematic Research Report  |  December 11, 2026", 9.5, bold=True)
fix(cov, [6.5, CW - 6.5])

body = doc.add_table(rows=1, cols=2)
borders(body)
body.autofit = False
side, main = body.rows[0].cells
shade(side, "D9D2C9")
tcpr = side._tc.get_or_add_tcPr()
for tag, v in (("w:textDirection", "btLr"), ("w:vAlign", "center")):
    e = OxmlElement(tag)
    e.set(qn("w:val"), v)
    tcpr.append(e)
p = side.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
rich(p, "Banking Sector Update", 16, bold=True)
main.paragraphs[0].paragraph_format.space_after = Pt(2)
rich(main.paragraphs[0], "Executive Summary", 12, "8B1E1E", True)
view("What the screen does", "We rank 30 listed banks on 17 measures in five pillars: profitability, asset quality, "
     "growth, balance sheet and valuation. Each measure is scored against the peer average with fixed weights. "
     "It is a way to order research effort and is not a rating.", main)
view("Who ranks highest", f"{', '.join(d['Bank'] for d in dash[:5])} lead on our current weights. "
     f"{dash[0]['Bank']} and {dash[1]['Bank']} also rank in the top two under the balanced weighting.", main)
view("What the back-test shows", f"Scores built from past actuals and the price on 30 June of 2024, 2025 and 2026 "
     f"were followed by {pct(dflt[6])} a year for the top six banks, {pct(dflt[7])} for the bottom six and "
     f"{pct(ew_pa)} for all 30. These are hypothetical results.", main)
view("What worked and what did not", "Asset quality and balance sheet strength put the better banks on top in all "
     "three periods. Past growth did the opposite in all three.", main)
view("How much weight to put on it", f"Limited. The mean monthly information coefficient is {num(dflt[1],3)} "
     f"(t-statistic {num(dflt[2],1)}), there are only three score dates, and the top six lagged the bottom six "
     "in the first period.", main)
para("**Top ten on the screen**", size=9, after=1, keep=True, where=main)
rows = [["Rank", "Bank", "Score", "P/ABV FY27E (x)", "RoE FY27E (%)", "Rating"]]
rows += [[d["Rank"], d["Bank"], num(d["Composite"]), num(d["P/ABV FY27E"]), pc(d["RoE FY27E"]),
          RATED.get(d["Bank"], ("NR",))[0]] for d in dash[:10]]
k = main.add_table(rows=len(rows), cols=6)
borders(k, top="single", bottom="single", insideH="single")
for i, r in enumerate(rows):
    for j, v in enumerate(r):
        c = k.cell(i, j)
        c.paragraphs[0].paragraph_format.space_after = Pt(0)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT if j < 2 else WD_ALIGN_PARAGRAPH.RIGHT
        rich(c.paragraphs[0], str(v), 8.5, bold=i == 0)
        if i == 0:
            shade(c, "D9D2C9")
fix(k, [1.2, 6.2, 1.6, 2.8, 2.6, 2.0])
p = main.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, "**Prashant Kumar**\nprashantkumar@sunidhi.com\nPhone: +91-022-6677 1669", 9)
fix(body, [1.1, CW - 1.1])

# ---------------------------------------------------------------- contents
newpage()
para("Contents", size=14, color="8B1E1E", bold=True, justify=False)
TOC = ["Why a quant screen", "How the screen is built", "What the screen shows today",
       "Has the ranking worked?", "Limits of the work", "Bank-wise measures", "Disclosures and disclaimer"]
table([["Section", "Page"]] + [[t, str(PAGES.get(t, ""))] for t in TOC], [15.2, 3.0], size=10, band=False)

# ================================================================ theme
chapter("Why a quant screen")
para("Thirty banks differ in size, ownership, loan mix and price. Reading each one separately makes it hard to "
     "see which combine good returns, a clean book and a fair price. A screen applies the same measures and the "
     "same rules to all of them. It is repeatable and open to checking.")
para("It does not replace company analysis. It cannot weigh management, governance, regulation or events that "
     "have not yet reached the numbers. We use it to decide where to look harder.")
sub("The questions we ask")
bullets(["**Which banks score best** on returns, asset quality, growth, balance sheet and price together?",
         "**Which are strong but already priced for it**, and which are cheap for a reason?",
         "**Would the same rules have helped** in picking banks over the past two and a half years?"])

# ================================================================ method
chapter("How the screen is built")
sub("Data", [f"Financial ratios are taken from our bank models: FY24 to FY26 are actuals, FY27 and FY28 our "
             f"estimates. Share prices are public market data to {end:%d %B %Y}, adjusted for splits and "
             "dividends. The universe is 17 private banks (including AU Small Finance Bank), 9 public sector "
             "banks and 4 small finance banks."])
W_ = {w[0]: w[1] for w in weights}
table_ex("The 17 measures and pillar weights", "Sunidhi Research", [
    ["Pillar (weight)", "Measures", "Better when"],
    [f"Profitability ({W_['Profitability']}%)", "RoA, RoE, NIM (FY27E); cost to income (FY27E)", "Higher returns and margin; lower cost"],
    [f"Asset quality ({W_['Asset quality']}%)", "Gross and net NPA (FY26); credit cost (FY27E); fall in gross NPA over FY24-26", "Lower NPA and cost; bigger fall"],
    [f"Growth ({W_['Growth']}%)", "Annual growth in advances, deposits and net profit, FY26-28E", "Higher"],
    [f"Balance sheet ({W_['Balance sheet']}%)", "CASA ratio, credit-deposit ratio, Tier 1 (FY26)", "Higher CASA and capital; lower CD ratio"],
    [f"Valuation ({W_['Valuation']}%)", "P/ABV and P/E on FY27E; P/ABV against the level RoE implies", "Cheaper"],
], [4.0, 9.2, 5.0], size=8, wrap_left=True)
sub("Scoring")
para("**Step 1.** Each measure becomes a z-score: the bank's value less the peer average, divided by the "
     f"standard deviation. The sign is reversed where lower is better, and each score is capped at +/-{cap}.")
para("**Step 2.** The pillar score is the average of the z-scores in it. A measure with no meaning, such as "
     "profit growth from a loss, is left out and not counted as zero.")
para("**Step 3.** The composite is the weighted average of the five pillars. Zero is the peer average and +1 "
     "is one standard deviation better.")
lead = dash[0]
tw = sum(w[1] for w in weights)
table_ex(f"Worked example: {lead['Bank']}", "Sunidhi Research",
         [["Pillar", "Pillar score", "Weight (%)", "Contribution"]]
         + [[w[0], num(lead[w[0]]), f"{w[1]:.0f}", num(lead[w[0]] * w[1] / tw, 3)] for w in weights]
         + [["Composite", "", "100", num(lead["Composite"], 3)]], [7.2, 3.6, 3.6, 3.8], size=8.5)

def scatter(ax):
    xs = [r["RoE FY27E"] * 100 for r in metrics]
    for g, c in (("Private", RED), ("PSU", BROWN), ("SFB", ORG)):
        ax.scatter([r["RoE FY27E"] * 100 for r in metrics if r["Group"] == g],
                   [r["P/ABV FY27E"] for r in metrics if r["Group"] == g], color=c, s=18, label=g)
    ax.plot([min(xs), max(xs)], [icpt + slope * min(xs) / 100, icpt + slope * max(xs) / 100], color=GREY,
            label="Fitted line")
    for r in metrics:
        if r["P/ABV FY27E"] > 1.9 or r["RoE FY27E"] > 0.17 or r["RoE FY27E"] < 0.07:
            ax.annotate(short(r["Bank"]), (r["RoE FY27E"] * 100, r["P/ABV FY27E"]), fontsize=6.5,
                        xytext=(3, 1), textcoords="offset points")
    ax.set_xlabel("RoE FY27E (%)")
    ax.set_ylabel("P/ABV FY27E (x)")
    legend(ax, 4)

sub("Price against return on equity", [
    f"Across the 30 banks the fitted line is P/ABV = {icpt:.2f} + {slope:.2f} x RoE. It explains only about "
    f"{r2*100:.0f}% of the differences in multiples (R-squared {r2:.2f}), so the gap to the line is one signal "
    "among 17 and not a fair value."])
place(chart_ex("P/ABV against RoE, FY27E", "Sunidhi Research",
               ["Bank", "RoE FY27E", "P/ABV FY27E (x)"],
               [[r["Bank"], r["RoE FY27E"], r["P/ABV FY27E"]] for r in metrics], scatter))

# ================================================================ today
chapter("What the screen shows today")
para(f"{dash[0]['Bank']}, {dash[1]['Bank']} and {dash[2]['Bank']} head the ranking. ICICI Bank ranks 14th, HDFC Bank 22nd "
     "and Axis Bank 23rd: they score above average on returns and asset quality, but valuation pulls them down.")
place(chart_ex("Composite score by bank", "Sunidhi Research", ["Bank", "Composite score"],
               [[short(d["Bank"]), d["Composite"]] for d in dash],
               bars([short(d["Bank"]) for d in dash], [[d["Composite"] for d in dash]], [""], value_labels=False,
                    rot=90), xchart=("bar", [1])))
table_ex("Full ranking with pillar scores", "Sunidhi Research. Strong: the four non-valuation pillars average zero or "
         "better. Cheap: valuation pillar zero or better",
         [["Rank", "Bank", "Score", "Profit-ability", "Asset quality", "Growth", "Balance sheet", "Valuation", "Profile"]]
         + [[d["Rank"], d["Bank"], num(d["Composite"]), *[num(d[x]) for x in PILLARS], d["Profile"]] for d in dash],
         [0.9, 4.4, 1.25, 1.45, 1.4, 1.4, 1.4, 1.5, 3.4], size=7.5)
for row_ in doc.tables[-1].rows:
    row_.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
sub("Does the order depend on the weights?", [
    "A bank that stays near the top under every weighting is a firmer result than one that depends on a single "
    "choice. The balanced, quality, value and growth weightings put 20/20/20/20/20, 30/35/10/20/5, "
    "15/15/10/10/50 and 20/15/40/10/15 on profitability, asset quality, growth, balance sheet and valuation."])
table_ex("Rank under other weightings", "Sunidhi Research",
         [["Bank", "Our weights", "Balanced", "Quality", "Value", "Growth"]]
         + [[d["Bank"], d["Rank"], d["Balanced rank"], d["Quality rank"], d["Value rank"], d["Growth rank"]] for d in dash],
         [5.7, 2.5, 2.5, 2.5, 2.5, 2.5], size=7.5)
sub("The screen and our ratings", [
    "The screen compares standalone ratios with fixed weights. Our ratings come from company analysis, including "
    "subsidiaries, franchise quality and forecasts, so the two can differ. This is most visible for HDFC Bank, "
    "ICICI Bank and Axis Bank, where the valuation pillar pulls the score down. Banks not listed below are not "
    "rated (NR), and a high or low rank is not a rating on them."])
cov7 = sorted(RATED, key=lambda n: DB[n]["Rank"])
table_ex("Covered banks: screen rank and our rating", "Sunidhi Research. Rating and target are from the latest result "
         "update on each bank; upside is on the price used in this screen",
         [["Bank", "Screen rank", "Rating", "CMP (₹)", "Target (₹)", "Upside (%)"]]
         + [[n, DB[n]["Rank"], RATED[n][0], f0(CMP[n]), f0(RATED[n][1]), f"{(RATED[n][1]/CMP[n]-1)*100:.0f}"] for n in cov7],
         [5.7, 2.5, 2.5, 2.5, 2.5, 2.5], size=8.5)

# ================================================================ back-test
chapter("Has the ranking worked?")
para("We rebuilt the ranking at 30 June 2024, 2025 and 2026 from the latest actuals then published and the share "
     "price on the day, and held each for twelve months (the latest is still running). We compare the six "
     "highest-scored banks with the six lowest and with all 30, equally weighted and reset monthly, on total "
     "return including dividends.")
para("**These results are hypothetical.** No portfolio was run. They ignore trading costs, taxes and liquidity, "
     "use today's list of banks, and cannot use the estimates of the time, so forecasts in the current screen are "
     "replaced by actuals. Past performance is not necessarily indicative of future results.")
dates = [dt.datetime(2024, 6, 30)] + [r[0] for r in mo]
cum = [[0] + [r[i] * 100 for r in mo] for i in (6, 7, 2)]
labs = [d.strftime("%b-%y") for d in dates]
place(chart_ex("Cumulative total return, current weights (%)", "Public market data, Sunidhi Research",
               ["Month", "Top 6", "Bottom 6", "All 30"],
               [[l, cum[0][i], cum[1][i], cum[2][i]] for i, l in enumerate(labs)],
               lines(labs, cum, ["Top 6", "Bottom 6", "All 30"], step=3, fmt="{:.0f}"), xchart=("line", [1, 2, 3])))
table_ex("Results by version of the score", "Sunidhi Research. IC: monthly rank correlation of score with return; "
         "zero means no link. A t-statistic below about 2 could easily be luck",
         [["Score tested", "Mean IC", "t-stat", "Months IC > 0 (%)", "Top 6 p.a. (%)", "Bottom 6 p.a. (%)", "Spread p.a. (%)"]]
         + [[s[0] + (" pillar only" if s[0] in PILLARS else ""), num(s[1], 3), num(s[2], 1), pc(s[3], 0), pc(s[6]), pc(s[7]), pc(s[8])]
            for s in summary], [5.2, 1.9, 1.6, 2.5, 2.3, 2.4, 2.3], size=8)
table_ex("Top six less bottom six by holding period (%, not annualised)", "Sunidhi Research",
         [["Score tested", "Jul-24 to Jun-25", "Jul-25 to Jun-26", "Jul-26 to date"]]
         + [[r[0] + (" pillar only" if r[0] in PILLARS else ""), pc(r[1]), pc(r[2]), pc(r[3])] for r in by_year],
         [6.6, 3.9, 3.9, 3.8], size=8)
place(chart_ex("Mean monthly information coefficient", "Sunidhi Research", ["Score tested", "Mean IC"],
               [[s[0], s[1]] for s in summary],
               bars([s[0].replace("Default, within group", "Within group").replace("Default", "Our weights") for s in summary],
                    [[s[1] for s in summary]], [""], fmt="{:.2f}", rot=35), xchart=("bar", [1]), fmt="0.000"))
first = {}
for row in panel:
    when = row[0]
    key = 2024 if when <= dt.datetime(2025, 6, 30) else 2025 if when <= dt.datetime(2026, 6, 30) else 2026
    first.setdefault(key, when)
ranked = {y: sorted((r for r in panel if r[0] == first[y]), key=lambda r: -r[4]) for y in first}
table_ex("Banks picked at each score date", "Sunidhi Research",
         [["Position", "30 June 2024", "30 June 2025", "30 June 2026"]]
         + [[f"Top {i+1}"] + [ranked[y][i][1] for y in (2024, 2025, 2026)] for i in range(6)]
         + [[f"Bottom {6-i}"] + [ranked[y][24 + i][1] for y in (2024, 2025, 2026)] for i in range(6)],
         [2.4, 5.3, 5.3, 5.2], size=8, wrap_left=True)
sub("Our reading")
bullets([
    f"**The full score was uneven.** The top six trailed by {abs(YR['Default'][1])*100:.0f}% in the first period "
    f"and led by {YR['Default'][2]*100:.0f}% and {YR['Default'][3]*100:.0f}% in the next two.",
    f"**Comparing like with like helped.** Scoring each bank against its own group kept the top six ahead in all "
    f"three periods, with a mean IC of {num(grp[1],3)}.",
    "**Asset quality and balance sheet strength** gave positive spreads in all three periods.",
    "**Growth ranked banks the wrong way** in all three periods: faster past growth was followed by weaker returns.",
    "**We have not changed the weights.** Eleven versions were tested, and the best of eleven will usually look "
    "better than it is."])

# ================================================================ limits
chapter("Limits of the work")
bullets([
    "**Short history.** Three score dates cover too little of a market cycle to prove that the score works.",
    "**Dependent readings.** Each score is held for twelve months, so the monthly t-statistic overstates the evidence.",
    "**Hindsight.** The bank list is today's, and historical figures include later restatements and bonus adjustments.",
    "**Estimates.** The forward measures in the current screen are only as good as our forecasts.",
    "**Small groups.** There are only four small finance banks in their own group, so within-group scores for them are unreliable.",
    "**One-off moves.** Sharp price moves, such as IndusInd Bank in March 2025, are left in as they happened.",
    "**Outside the numbers.** Management, governance, regulation and events after the data date are not scored."])

# ================================================================ appendix
chapter("Bank-wise measures")
def appendix(title, keys, fmts, labels):
    table_ex(title, "Company, Sunidhi Research",
             [["Bank"] + labels] + [[r["Bank"]] + [f(r[k_]) for k_, f in zip(keys, fmts)] for r in metrics],
             [5.8] + [12.4 / len(keys)] * len(keys), size=7.5)
p1, p2 = (lambda v: pc(v, 1) if isinstance(v, (int, float)) else "n.a."), (lambda v: pc(v, 2) if isinstance(v, (int, float)) else "n.a.")
x2 = lambda v: f2(v) if isinstance(v, (int, float)) else "n.a."
appendix("Profitability, FY27E (%)", NAMES[0:4], [p2, p1, p2, p1], ["RoA", "RoE", "NIM", "Cost to income"])
appendix("Asset quality (%)", NAMES[4:8], [p2, p2, p2, p2], ["Gross NPA FY26", "Net NPA FY26", "Credit cost FY27E", "Fall in gross NPA FY24-26"])
appendix("Growth, FY26-28E (% a year)", NAMES[8:11], [p1, p1, p1], ["Advances", "Deposits", "Net profit"])
appendix("Balance sheet, FY26 (%)", NAMES[11:14], [p1, p1, p1], ["CASA", "Credit-deposit", "Tier 1"])
appendix("Valuation, FY27E", NAMES[14:17], [x2, x2, p1], ["P/ABV (x)", "P/E (x)", "P/ABV gap to RoE line (%)"])

# ================================================================ disclaimer (same wording and layout as the other reports)
src_py = open(HOUSE + r"\report.py", encoding="utf-8").read()
block = src_py[src_py.index("chapter('Disclosures and disclaimer')"):src_py.index("doc.save(OUT + NAME + '.docx')")]
exec(block.replace("10-12-2026", "11-12-2026"))

doc.save(OUT + NAME + ".docx")
for ws in xb.worksheets:
    ws.sheet_view.showGridLines = False
idx.column_dimensions["B"].width = 70
idx.column_dimensions["C"].width = 60
xb.save(OUT + "Bank Quant Screen_Data and Charts.xlsx")
import subprocess, sys  # keep CMP linked to live stock cells
subprocess.run([sys.executable, r"D:\AI Work\Quant Analysis\live_prices.py", OUT + "Bank Quant Screen_Data and Charts.xlsx"], check=True)

# ---------------------------------------------------------------- PDF + page numbers
import win32com.client as w32, pymupdf
import tempfile, shutil
TMP = os.path.join(tempfile.gettempdir(), NAME + ".pdf")
word = w32.DispatchEx("Word.Application")
word.Visible, word.DisplayAlerts = False, 0
try:
    d_ = word.Documents.Open(OUT + NAME + ".docx", False, True)
    d_.ExportAsFixedFormat(TMP, 17)
    d_.Close(False)
finally:
    word.Quit()
pdf = pymupdf.open(TMP)
pages = {}
for t in TOC:
    for i in range(2, len(pdf)):
        if any(l.strip().lower() == t.lower() for l in pdf[i].get_text().split("\n")):
            pages[t] = i + 1
            break
json.dump(pages, open(HERE + r"\pages.json", "w"))
print("pages", len(pdf), "exhibits", EXN[0], pages)
pdf.close()
try:
    shutil.copy2(TMP, OUT + NAME + ".pdf")
    print("PDF written")
except PermissionError:
    print("PDF is open elsewhere; new copy left at", TMP)
