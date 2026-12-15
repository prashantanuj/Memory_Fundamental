"""Client research report (thematic report layout) for the NBFC quant screen."""
import os, re, sys, json
HERE = os.path.dirname(os.path.abspath(__file__))
exec(open(HERE + r"\data.py", encoding="utf-8").read())
import tempfile, shutil
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font as XF, PatternFill, Alignment
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HOUSE = r"D:\AI Work\Misc Research Work\Sector Studies\Private Bank NIM and Treasury Analysis\Thematic Report\Working"
OUT = FOLDER + "\\"
NAME = "NBFC Quant Screen_Thematic Report_Sunidhi11122026"
PAGES = json.load(open(HERE + r"\pages.json")) if os.path.exists(HERE + r"\pages.json") else {}
RED, TAN, ORG, DARK, GREY, BROWN = "#E8736B", "#CDB09C", "#F2A65A", "#8B1E1E", "#8C8C8C", "#7A5C4A"
PAL = [RED, TAN, ORG, GREY, BROWN, DARK]
plt.rcParams.update({"font.family": "Calibri", "font.size": 8, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.spines.left": False, "axes.grid": True, "axes.grid.axis": "y", "grid.color": "#E5E5E5",
                     "axes.axisbelow": True})
S, CH = HOUSE, os.path.join(HERE, "charts") + "\\"
os.makedirs(CH, exist_ok=True)
exec(open(HOUSE + r"\helpers.py", encoding="utf-8").read().replace("Banking Sector Update", "NBFC Sector Update"))

def view(title, text, where=None):
    para(f"**{title}**", size=9.5, after=0, keep=True, where=where)
    para(text, size=9.5, after=3, where=where)

def left_col(j):
    for row_ in doc.tables[-1].rows:
        row_.cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT

RATED = {"LIC Housing Finance": ("BUY", 735)}
short = lambda n: (n.replace(" Financial Services", "").replace(" Housing Finance", " HF").replace(" Housing Fin", " HF")
                   .replace(" Finance", "").replace(" Capital", " Cap").replace(" Inv & Fin", "").replace(" Business Fin", ""))

# ---------------------------------------------------------------- cover
cov = doc.add_table(rows=1, cols=2)
borders(cov, bottom="single")
cov.autofit = False
a, b_ = cov.rows[0].cells
a.paragraphs[0].add_run().add_picture(HOUSE + r"\logo.png", width=Cm(5.2))
rich(a.add_paragraph(), "Institutional Research", 13, "8B1E1E", True)
p = b_.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, "NBFC Sector", 24, "8B1E1E", True)
p.paragraph_format.space_after = Pt(0)
for text, size, color in (("Quant screen of 31 lenders: a useful map of the sector, not yet a guide to returns", 12, "8B1E1E"),
                          ("Thematic Research Report  |  December 11, 2026", 9.5, None)):
    p = b_.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rich(p, text, size, color, True)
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
rich(p, "NBFC Sector Update", 16, bold=True)
main.paragraphs[0].paragraph_format.space_after = Pt(2)
rich(main.paragraphs[0], "Executive Summary", 12, "8B1E1E", True)
view("What the screen does", "We rank 31 listed non-bank lenders on 16 measures in five pillars: profitability, asset "
     "quality, growth, balance sheet and valuation. Each company is scored against its own group: diversified, "
     "housing or specialised. It is a way to order research effort and is not a rating.", main)
view("Who ranks highest", ", ".join(d["Company"] for d in dash[:5]) + " lead on our current weights.", main)
view("What the back-test shows", f"The top six returned {pct(dflt[6])} a year from July 2024, the bottom six "
     f"{pct(dflt[7])} and all listed lenders {pct(ew_pa)}. These are hypothetical results.", main)
view("Our conclusion", f"The score has not predicted share price returns. The mean monthly information coefficient is "
     f"{num(dflt[1],3)} (t-statistic {num(dflt[2],1)}), and no version had the top six ahead in all three periods. "
     "We use the screen to compare fundamentals and price, not to time stocks.", main)
para("**Top ten on the screen**", size=9, after=1, keep=True, where=main)
rows = [["Rank", "Company", "Group", "Score", "P/ABV FY27E (x)", "RoE FY27E (%)", "Rating"]]
rows += [[d["Rank"], d["Company"], d["Group"], num(d["Composite"]), num(d["P/ABV FY27E"]), pc(d["RoE FY27E"]),
          RATED.get(d["Company"], ("NR",))[0]] for d in dash[:10]]
k = main.add_table(rows=len(rows), cols=7)
borders(k, top="single", bottom="single", insideH="single")
for i, r in enumerate(rows):
    for j, v in enumerate(r):
        c = k.cell(i, j)
        c.paragraphs[0].paragraph_format.space_after = Pt(0)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT if j < 3 else WD_ALIGN_PARAGRAPH.RIGHT
        rich(c.paragraphs[0], str(v), 8, bold=i == 0)
        if i == 0:
            shade(c, "D9D2C9")
fix(k, [1.0, 5.0, 2.3, 1.2, 2.4, 2.2, 1.5])
p = main.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, "**Prashant Kumar**\nprashantkumar@sunidhi.com\nPhone: +91-022-6677 1669", 9)
fix(body, [1.1, CW - 1.1])

newpage()
para("Contents", size=14, color="8B1E1E", bold=True, justify=False)
TOC = ["Why a quant screen", "How the screen is built", "What the screen shows today",
       "Has the ranking worked?", "Limits of the work", "Company-wise measures", "Disclosures and disclaimer"]
table([["Section", "Page"]] + [[t, str(PAGES.get(t, ""))] for t in TOC], [15.2, 3.0], size=10, band=False)

chapter("Why a quant screen")
para("Non-bank lenders range from home loans to microfinance and gold. Their margins, losses and capital differ "
     "widely, which makes comparison by eye unreliable. A screen applies the same measures and rules to all of "
     "them, comparing each with similar businesses. It is repeatable and open to checking.")
para("It does not replace company analysis. Funding access, underwriting culture, governance and regulation can "
     "matter more for an NBFC than any ratio, and none of them is scored here.")
sub("The questions we ask")
bullets(["**Which lenders score best** within their group on returns, asset quality, growth, balance sheet and price?",
         "**Which are strong but already priced for it**, and which are cheap for a reason?",
         "**Would the same rules have helped** in picking stocks over the past two and a half years?"])

chapter("How the screen is built")
sub("Data", [f"Financial ratios are from our company models: FY24 to FY26 actuals, FY27 and FY28 our estimates. Share "
             f"prices are public market data to {end:%d %B %Y}, adjusted for splits and dividends. Jio Financial "
             "Services is left out because most lending measures are not yet meaningful for it."])
table_ex("Peer groups", "Sunidhi Research", [["Group", "Companies"]] +
         [[g, ", ".join(r["Company"] for r in metrics if r["Group"] == g)] for g in ("Diversified", "Housing", "Specialised")],
         [3.0, 15.2], size=8, wrap_left=True)
table_ex("The 16 measures and pillar weights", "Sunidhi Research", [
    ["Pillar (weight)", "Measures", "Better when"],
    [f"Profitability ({W_['Profitability']}%)", "RoA, RoE, NIM, cost to income, operating cost to assets (FY27E)", "Higher returns and margin; lower cost"],
    [f"Asset quality ({W_['Asset quality']}%)", "Net NPA (FY26); credit cost (FY27E); fall in net NPA over FY24-26", "Lower NPA and cost; bigger fall"],
    [f"Growth ({W_['Growth']}%)", "Annual growth in advances, net interest income and net profit, FY26-28E", "Higher"],
    [f"Balance sheet ({W_['Balance sheet']}%)", "Capital adequacy and leverage (RoE / RoA), FY26", "More capital; lower leverage"],
    [f"Valuation ({W_['Valuation']}%)", "P/ABV and P/E on FY27E; P/ABV against the level RoE implies", "Cheaper"],
], [4.0, 9.4, 4.8], size=8, wrap_left=True)
sub("Scoring")
para("**Step 1.** Each measure becomes a z-score: the company's value less its group average, divided by the group "
     f"standard deviation. The sign is reversed where lower is better, and each score is capped at +/-{cap}.")
para("**Step 2.** The pillar score is the average of its z-scores. A measure with no meaning is left out.")
para("**Step 3.** The composite is the weighted average of the five pillars. Zero is the group average.")
lead = dash[0]
tw = sum(w[1] for w in weights)
table_ex(f"Worked example: {lead['Company']}", "Sunidhi Research",
         [["Pillar", "Pillar score", "Weight (%)", "Contribution"]]
         + [[w[0], num(lead[w[0]]), f"{w[1]:.0f}", num(lead[w[0]] * w[1] / tw, 3)] for w in weights]
         + [["Composite", "", "100", num(lead["Composite"], 3)]], [7.2, 3.6, 3.6, 3.8], size=8.5)

def scatter(ax):
    xs = [r["RoE FY27E"] * 100 for r in metrics]
    for g, c in (("Diversified", RED), ("Housing", BROWN), ("Specialised", ORG)):
        ax.scatter([r["RoE FY27E"] * 100 for r in metrics if r["Group"] == g],
                   [r["P/ABV FY27E"] for r in metrics if r["Group"] == g], color=c, s=18, label=g)
    ax.plot([min(xs), max(xs)], [icpt + slope * min(xs) / 100, icpt + slope * max(xs) / 100], color=GREY,
            label="Fitted line")
    for r in metrics:
        if r["P/ABV FY27E"] > 3 or r["RoE FY27E"] > 0.2 or r["RoE FY27E"] < 0.09:
            ax.annotate(short(r["Company"]), (r["RoE FY27E"] * 100, r["P/ABV FY27E"]), fontsize=6.5,
                        xytext=(3, 1), textcoords="offset points")
    ax.set_xlabel("RoE FY27E (%)")
    ax.set_ylabel("P/ABV FY27E (x)")
    legend(ax, 4)

sub("Price against return on equity", [
    f"Across the {N} companies the fitted line is P/ABV = {icpt:.2f} + {slope:.2f} x RoE. It explains only about "
    f"{r2*100:.0f}% of the differences in multiples (R-squared {r2:.2f}), so the gap to the line is one signal "
    "among 16 and not a fair value."])
place(chart_ex("P/ABV against RoE, FY27E", "Sunidhi Research", ["Company", "RoE FY27E", "P/ABV FY27E (x)"],
               [[r["Company"], r["RoE FY27E"], r["P/ABV FY27E"]] for r in metrics], scatter))

chapter("What the screen shows today")
para(f"{dash[0]['Company']}, {dash[1]['Company']} and {dash[2]['Company']} head the ranking. A score compares a "
     "company with its own group, so it says that a lender looks good for its type, not that its type is the best.")
place(chart_ex("Composite score by company", "Sunidhi Research", ["Company", "Composite score"],
               [[short(d["Company"]), d["Composite"]] for d in dash],
               bars([short(d["Company"]) for d in dash], [[d["Composite"] for d in dash]], [""], value_labels=False, rot=90),
               xchart=("bar", [1])))
table_ex("Full ranking with pillar scores", "Sunidhi Research. Strong: the four non-valuation pillars average zero or "
         "better. Cheap: valuation pillar zero or better",
         [["Rank", "Company", "Group", "Score", "Profit-ability", "Asset quality", "Growth", "Balance sheet", "Valu-ation", "Profile"]]
         + [[d["Rank"], d["Company"], d["Group"], num(d["Composite"]), *[num(d[x]) for x in PILLARS], d["Profile"]] for d in dash],
         [0.9, 3.9, 2.0, 1.1, 1.35, 1.3, 1.3, 1.3, 1.3, 3.0], size=7)
left_col(1)
left_col(2)
sub("Does the order depend on the weights?", [
    "The balanced, quality, value and growth weightings put 20/20/20/20/20, 30/35/10/20/5, 15/15/10/10/50 and "
    "20/15/40/10/15 on profitability, asset quality, growth, balance sheet and valuation."])
table_ex("Rank under other weightings", "Sunidhi Research",
         [["Company", "Our weights", "Balanced", "Quality", "Value", "Growth"]]
         + [[d["Company"], d["Rank"], d["Balanced rank"], d["Quality rank"], d["Value rank"], d["Growth rank"]] for d in dash],
         [5.7, 2.5, 2.5, 2.5, 2.5, 2.5], size=7.5)
lic = DB["LIC Housing Finance"]
sub("The screen and our ratings", [
    f"We have a rating on one company in this list. LIC Housing Finance is rated BUY with a target of ₹735, "
    f"{(735/CMP['LIC Housing Finance']-1)*100:.0f}% above the price of ₹{CMP['LIC Housing Finance']:,.0f} used here, and "
    f"ranks {lic['Rank']} of {N} on the screen. Its valuation pillar scores {num(lic['Valuation'])} and its growth "
    f"and balance sheet pillars {num(lic['Growth'])} and {num(lic['Balance sheet'])}. All other companies are not "
    "rated (NR), and a high or low rank is not a rating on them."])

chapter("Has the ranking worked?")
para("We rebuilt the ranking at 30 June 2024, 2025 and 2026 from the latest actuals then published and the share "
     f"price on the day, using only companies already listed ({COUNT[2024]}, {COUNT[2025]} and {COUNT[2026]}). Each was "
     "held for twelve months (the latest is still running). We compare the top six with the bottom six and with all, "
     "equally weighted, on total return including dividends.")
para("**These results are hypothetical.** No portfolio was run. They ignore trading costs, taxes and liquidity, use "
     "today's list of companies and replace past estimates with actuals. Past performance is not necessarily "
     "indicative of future results.")
dates = [dt.datetime(2024, 6, 30)] + [r[0] for r in mo]
cum = [[0] + [r[i] * 100 for r in mo] for i in (6, 7, 2)]
labs = [d.strftime("%b-%y") for d in dates]
place(chart_ex("Cumulative total return, current weights (%)", "Public market data, Sunidhi Research",
               ["Month", "Top 6", "Bottom 6", "All listed"], [[l, cum[0][i], cum[1][i], cum[2][i]] for i, l in enumerate(labs)],
               lines(labs, cum, ["Top 6", "Bottom 6", "All listed"], step=3, fmt="{:.0f}"), xchart=("line", [1, 2, 3])))
table_ex("Results by version of the score", "Sunidhi Research. IC: monthly rank correlation of score with return; zero "
         "means no link. A t-statistic below about 2 could easily be luck",
         [["Score tested", "Mean IC", "t-stat", "Months IC > 0 (%)", "Top 6 p.a. (%)", "Bottom 6 p.a. (%)", "Spread p.a. (%)"]]
         + [[s[0] + (" pillar only" if s[0] in PILLARS else ""), num(s[1], 3), num(s[2], 1), pc(s[3], 0), pc(s[6]), pc(s[7]), pc(s[8])]
            for s in summary], [5.2, 1.9, 1.6, 2.5, 2.3, 2.4, 2.3], size=8)
table_ex("Top six less bottom six by holding period (%, not annualised)", "Sunidhi Research",
         [["Score tested", "Jul-24 to Jun-25", "Jul-25 to Jun-26", "Jul-26 to date"]]
         + [[r[0] + (" pillar only" if r[0] in PILLARS else ""), pc(r[1]), pc(r[2]), pc(r[3])] for r in by_year],
         [6.6, 3.9, 3.9, 3.8], size=8)
place(chart_ex("Mean monthly information coefficient", "Sunidhi Research", ["Score tested", "Mean IC"],
               [[s[0], s[1]] for s in summary],
               bars([s[0].replace("Default, all NBFCs", "All-NBFC peers").replace("Default", "Our weights") for s in summary],
                    [[s[1] for s in summary]], [""], fmt="{:.2f}", rot=35), xchart=("bar", [1]), fmt="0.000"))
table_ex("Companies picked at each score date", "Sunidhi Research",
         [["Position", "30 June 2024", "30 June 2025", "30 June 2026"]]
         + [[f"Top {i+1}"] + [ranked[y][i][1] for y in (2024, 2025, 2026)] for i in range(6)]
         + [[f"Bottom {6-i}"] + [ranked[y][COUNT[y] - 6 + i][1] for y in (2024, 2025, 2026)] for i in range(6)],
         [2.4, 5.3, 5.3, 5.2], size=8, wrap_left=True)
sub("Our reading")
bullets([
    "**The score did not separate winners from losers.** The top six led the bottom six only in the second period.",
    f"**Nothing is statistically reliable.** The largest t-statistic in size across eleven versions was {num(best_t,1)}.",
    "**No pillar was reliable.** Each of the five trailed in at least one period.",
    "**We have not changed the weights.** Fitting them to three score dates would only fit noise.",
    "**How we use it.** To compare a lender's fundamentals and price with similar companies, and to raise questions "
    "for company work."])

chapter("Limits of the work")
bullets([
    "**Short history.** Three score dates cover too little of a cycle to prove or disprove a score.",
    "**Mixed groups.** The specialised group combines gold, vehicle, MSME, microfinance and card lenders.",
    "**Recent listings.** Several large lenders have only a short price history.",
    "**Hindsight.** The company list is today's, and historical figures include later restatements and mergers.",
    "**Estimates.** The forward measures are only as good as our forecasts, and some companies have one-off years.",
    "**Outside the numbers.** Funding, governance, regulation and events after the data date are not scored."])

chapter("Company-wise measures")
def appendix(title, keys, fmts, labels):
    table_ex(title, "Company, Sunidhi Research",
             [["Company"] + labels] + [[r["Company"]] + [f(r[k_]) for k_, f in zip(keys, fmts)] for r in metrics],
             [5.8] + [12.4 / len(keys)] * len(keys), size=7.5)
p1, p2 = (lambda v: pc(v, 1)), (lambda v: pc(v, 2))
x2 = lambda v: f2(v) if isinstance(v, (int, float)) else "n.a."
appendix("Profitability, FY27E (%)", NAMES[0:5], [p2, p1, p2, p1, p2], ["RoA", "RoE", "NIM", "Cost to income", "Opex to assets"])
appendix("Asset quality (%)", NAMES[5:8], [p2, p2, p2], ["Net NPA FY26", "Credit cost FY27E", "Fall in net NPA FY24-26"])
appendix("Growth, FY26-28E (% a year)", NAMES[8:11], [p1, p1, p1], ["Advances", "Net interest income", "Net profit"])
appendix("Balance sheet, FY26", NAMES[11:13], [p1, x2], ["Capital adequacy (%)", "Leverage (x)"])
appendix("Valuation, FY27E", NAMES[13:16], [x2, x2, p1], ["P/ABV (x)", "P/E (x)", "P/ABV gap to RoE line (%)"])

src_py = open(HOUSE + r"\report.py", encoding="utf-8").read()
block = src_py[src_py.index("chapter('Disclosures and disclaimer')"):src_py.index("doc.save(OUT + NAME + '.docx')")]
exec(block.replace("10-12-2026", "11-12-2026"))
doc.save(OUT + NAME + ".docx")
for ws in xb.worksheets:
    ws.sheet_view.showGridLines = False
idx.column_dimensions["B"].width, idx.column_dimensions["C"].width = 70, 60
xb.save(OUT + "NBFC Quant Screen_Data and Charts.xlsx")
import subprocess, sys  # keep CMP linked to live stock cells
subprocess.run([sys.executable, r"D:\AI Work\Quant Analysis\live_prices.py", OUT + "NBFC Quant Screen_Data and Charts.xlsx"], check=True)

import win32com.client as w32, pymupdf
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
    print("PDF open elsewhere; copy at", TMP)
