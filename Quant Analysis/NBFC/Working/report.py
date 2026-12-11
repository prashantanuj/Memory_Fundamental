"""Detailed working report for the NBFC scorecard and back-test. usage: report.py <scratch dir>"""
import os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
exec(open(HERE + r"\data.py", encoding="utf-8").read())
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
IMG = sys.argv[1]
os.makedirs(IMG, exist_ok=True)
OUT = FOLDER + r"\NBFC Quant Analysis - Detailed Report.docx"
# chart settings and Word helpers are the same as in the bank report
bank = open(HERE + r"\..\..\Banks\Working\report.py", encoding="utf-8").read()
cut = lambda a, z: bank[bank.index(a):bank.index(z)]
exec(cut("NAVY, GREEN, RED, GREY", "plt.figure(figsize=(6.5, 6.6))"))
exec(cut("# ---------- document ----------", 'doc.add_paragraph("Quantitative Analysis of Indian Banks"'))

plt.figure(figsize=(6.5, 6.6))
plt.barh([d["Company"] for d in dash][::-1], [d["Composite"] for d in dash][::-1],
         color=[GREEN if d["Composite"] >= 0 else RED for d in dash][::-1])
plt.axvline(0, color="black", lw=0.8)
plt.xlabel("Composite score (0 = peer average)")
c_rank = save("rank.png")
plt.figure(figsize=(6.5, 4.4))
xs = [r["RoE FY27E"] * 100 for r in metrics]
for g, col in (("Diversified", NAVY), ("Housing", "#C55A11"), ("Specialised", GREEN)):
    plt.scatter([r["RoE FY27E"] * 100 for r in metrics if r["Group"] == g],
                [r["P/ABV FY27E"] for r in metrics if r["Group"] == g], color=col, label=g, s=22)
plt.plot([min(xs), max(xs)], [icpt + slope * min(xs) / 100, icpt + slope * max(xs) / 100], color=GREY,
         label="Fitted line")
for r in metrics:
    if r["P/ABV FY27E"] > 3 or r["RoE FY27E"] > 0.2 or r["RoE FY27E"] < 0.09:
        plt.annotate(r["Company"].split(" Finance")[0], (r["RoE FY27E"] * 100, r["P/ABV FY27E"]), fontsize=7,
                     xytext=(3, 2), textcoords="offset points")
plt.xlabel("RoE FY27E (%)")
plt.ylabel("P/ABV FY27E (x)")
plt.legend(frameon=False)
c_fit = save("fit.png")
plt.figure(figsize=(6.5, 3.4))
dates = [dt.datetime(2024, 6, 30)] + [r[0] for r in mo]
for idx, lab, col in ((6, "Top 6", GREEN), (7, "Bottom 6", RED), (2, "All listed", GREY)):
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

doc.add_paragraph("Quantitative Analysis of Indian NBFCs", style="Title")
P(f"Scorecard method, current ranking and back-test | {N} companies | Prices to {end:%d %B %Y}")
H("1. Summary")
P("The scorecard ranks 31 listed non-bank lenders on 16 measures in five pillars. It orders research effort. "
  "It is not a rating, a target price or a recommendation.")
bullets([
    "Top five on current weights: " + ", ".join(d["Company"] for d in dash[:5]) + ".",
    f"Back-test, July 2024 to {end:%d %B %Y}: the top six returned {pct(dflt[6])} a year, the bottom six "
    f"{pct(dflt[7])} and all listed companies equally weighted {pct(ew_pa)}.",
    f"There is no evidence that the score predicts returns. The mean monthly information coefficient is "
    f"{num(dflt[1],3)} (t-statistic {num(dflt[2],1)}).",
    "No version of the score, and no single pillar, had the top six ahead of the bottom six in all three periods."
    if not consistent else "Ahead in all three periods: " + ", ".join(consistent) + ".",
    "This differs from the bank screen, where asset quality and balance sheet strength worked. Use the NBFC "
    "ranking to describe companies, not to forecast their share prices."])
H("2. What is different from the bank screen")
table(["Item", "Banks", "NBFCs"], [
    ["Companies", "30", "31 (Jio Financial left out: most lending figures are blank)"],
    ["Measures", "17", "16: no gross NPA, CASA, deposits or Tier 1 in the file"],
    ["Peer comparison", "All banks", "Own group (below)"],
    ["Back-test universe", "All 30 at each date", f"Only those listed: {COUNT[2024]}, {COUNT[2025]} and {COUNT[2026]}"],
], [4.0, 3.5, 9.0], left=3)
P("A housing financier and a microfinance lender have very different margins, capital and credit cost, so each "
  "company is compared within one of three groups. This was set before the back-test was run.")
table(["Group", "Companies"], [[g, ", ".join(r["Company"] for r in metrics if r["Group"] == g)]
      for g in ("Diversified", "Housing", "Specialised")], [3.0, 13.5], left=2)
P("Specialised covers gold, vehicle, MSME, microfinance and credit card lenders.")
H("3. Data")
table(["Item", "Source", "Used in"], [
    ["Financial ratios, FY24A to FY28E", "Valuation file, NBFCs tab (our estimates)", "Both"],
    ["Current market price", "Snapshot from the valuation file when the scorecard was built", "Scorecard"],
    ["Daily closing prices", "Public market data; adjusted for splits and dividends", "Back-test"],
], [5.0, 8.5, 3.0], left=3)
H("4. The 16 measures")
table(["Pillar", "Measure", "Definition", "Period", "Better"],
      [[PILLAR_OF[n], n, *MEASURES[n]] for n in NAMES], [2.8, 3.8, 5.4, 3.2, 1.5], size=8.5, left=3)
H("5. How a score is built")
bullets([
    "Each measure becomes a z-score: the company's value less its group average, divided by the group standard "
    f"deviation. The sign is reversed where lower is better and the result is capped at +/-{cap}.",
    "The pillar score is the average of its z-scores. A measure with no meaning is left out, not counted as zero.",
    "The composite is the weighted average of the five pillars. Zero is the group average and +1 is one "
    "standard deviation better."], "List Number")
table(["Pillar", "In use", "Balanced", "Quality", "Value", "Growth tilt"],
      [[w[0]] + [f"{v:.0f}" for v in w[1:]] for w in weights], [4.5, 2.4, 2.4, 2.4, 2.4, 2.4])
lead = dash[0]
tw = sum(w[1] for w in weights)
H("Worked example", 2)
P(f"{lead['Company']} ranks first. Its pillar scores combine as follows.")
table(["Pillar", "Pillar score", "Weight", "Contribution"],
      [[w[0], num(lead[w[0]]), f"{w[1]:.0f}%", num(lead[w[0]] * w[1] / tw, 3)] for w in weights]
      + [["Composite", "", "100%", num(lead["Composite"], 3)]], [4.5, 3.0, 2.5, 3.0])
H("6. Price to book against return on equity")
P(f"Fitted P/ABV = {icpt:.2f} + {slope:.2f} x RoE, across all {N} companies. R-squared is {r2:.2f}, so RoE "
  f"explains only about {r2*100:.0f}% of the differences in multiples. The gap to this line is one signal among "
  "several and is not a fair value.")
figure(c_fit, "Chart 1: P/ABV against RoE, FY27E")
H("7. Current ranking")
table(["Rank", "Company", "Group", "Score", "Profit-ability", "Asset quality", "Growth", "Balance sheet", "Valua-tion", "Profile"],
      [[d["Rank"], d["Company"], d["Group"], num(d["Composite"]), *[num(d[p]) for p in PILLARS], d["Profile"]] for d in dash],
      [0.9, 3.6, 2.0, 1.1, 1.3, 1.3, 1.3, 1.3, 1.3, 2.9], size=7.5, left=3)
P("'Strong' means the four non-valuation pillars average zero or better; 'cheap' means the valuation pillar is "
  "zero or better.")
figure(c_rank, "Chart 2: composite score by company")
H("Rank under other weightings", 2)
table(["Company", "In use", "Balanced", "Quality", "Value", "Growth tilt"],
      [[d["Company"], d["Rank"], d["Balanced rank"], d["Quality rank"], d["Value rank"], d["Growth rank"]] for d in dash],
      [5.5, 2.0, 2.0, 2.0, 2.0, 2.0], size=8.5)
flags = [f"{d['Company']}: {d['Flags']}" for d in dash if d["Flags"]]
if flags:
    P("Flags: " + "; ".join(flags) + ".")
H("8. Back-test design")
bullets([
    "Score dates: 30 June 2024, 2025 and 2026, using FY24, FY25 and FY26 actuals and the price on the date.",
    f"Only companies already listed on the date are included ({COUNT[2024]}, {COUNT[2025]} and {COUNT[2026]}).",
    "Held twelve months; total return including dividends, measured monthly. Top six, bottom six and all, equally weighted.",
    "IC is the rank correlation each month between score and return; zero means no link.",
    "Past estimates are not available, so latest actuals replace forecasts and the latest year's growth replaces "
    "forecast growth. At the 2024 date there is no prior year for net NPA change or interest income growth."])
H("9. Back-test results")
table(["Score tested", "Mean IC", "t-stat", "Months IC > 0", "Top 6 p.a.", "Bottom 6 p.a.", "Spread p.a.", "Top 6 less all p.a."],
      [[s[0], num(s[1], 3), num(s[2], 1), pct(s[3], 0), pct(s[6]), pct(s[7]), pct(s[8]), pct(s[9])] for s in summary],
      [4.0, 1.6, 1.3, 1.7, 1.8, 1.9, 1.8, 2.4], size=8.5)
P(f"All listed companies equally weighted returned {pct(ew_total)} in total, or {pct(ew_pa)} a year.")
figure(c_cum, "Chart 3: cumulative return on current weights. Dotted lines mark new score dates.")
figure(c_ic, "Chart 4: mean monthly IC by score tested")
H("By holding year", 2)
table(["Score tested", "From Jul-2024", "From Jul-2025", "From Jul-2026 (part)"],
      [[r[0], pct(r[1]), pct(r[2]), pct(r[3])] for r in by_year], [6.0, 3.3, 3.3, 3.9])
H("Companies picked at each date", 2)
table(["Score date", "Top six", "Bottom six"],
      [[f"30 June {y}", "\n".join(r[1] for r in ranked[y][:6]), "\n".join(r[1] for r in ranked[y][-6:])]
       for y in (2024, 2025, 2026)], [3.0, 6.7, 6.7], left=3)
H("Reading the results", 2)
bullets([
    "The full score did not separate winners from losers: the top six led only in the second period.",
    f"No result is reliable: the largest t-statistic in size was {num(best_t,1)}, below the usual level of 2.",
    "Comparing across all NBFCs instead of within groups did worse.",
    "The weights have not been changed to improve the result. Doing so on three score dates would only fit noise."])
H("10. Data checks and points to confirm")
bullets([
    "Shriram Finance: FY24 EPS and book value per share in the valuation file predate the 5-for-1 split. The "
    "back-test divides them by 5. The valuation file has not been changed.",
    "Sammaan Capital: FY27E net interest income and margin are negative in the valuation file. Used as they stand; please confirm.",
    "Capri Global: the price series has an unadjusted step on 1 January 2024, before the back-test window.",
    "Recent listings enter the back-test only from the first score date after listing.",
    "Both workbooks were recalculated in Excel with no formula errors."])
H("11. Limitations")
bullets([
    "Three score dates are too few to prove or disprove that a score works.",
    "Groups mix different businesses, especially Specialised.",
    "The company list is today's; historical figures include later restatements and mergers.",
    "Trading costs, taxes and liquidity are ignored.",
    "Forward measures are only as good as the estimates.",
    "Management, governance, funding conditions and regulation are not scored, and matter a great deal for NBFCs."])
H("12. Files")
table(["File", "What it holds"], [
    ["NBFC Quant Model.xlsx", "Dashboard, Weights, Data, Metrics, Scores, Valuation Fit and Method tabs"],
    ["NBFC Quant Backtest.xlsx", "Summary, Monthly and Panel tabs"],
    ["prices.csv", "Daily prices"],
    ["Working\\make_build.py, build.py, verify.py", "Build and check the scorecard"],
    ["Working\\prices.py, make_backtest.py, backtest.py, verify_bt.py", "Prices and back-test"],
    ["Working\\data.py, report.py, house_report.py", "Build the two reports"],
], [7.5, 9.0], left=2)
H("Appendix: the underlying figures")
def appendix(title, keys, fmts, labels):
    H(title, 2)
    table(["Company"] + labels, [[r["Company"]] + [f(r[k]) for k, f in zip(keys, fmts)] for r in metrics],
          [5.0] + [11.5 / len(keys)] * len(keys), size=8)
p1, p2, x1 = (lambda v: pct(v, 1)), (lambda v: pct(v, 2)), (lambda v: num(v, 2))
appendix("A. Profitability, FY27E", NAMES[0:5], [p2, p1, p2, p1, p2], ["RoA", "RoE", "NIM", "Cost/Inc", "Opex/Assets"])
appendix("B. Asset quality", NAMES[5:8], [p2, p2, p2], ["Net NPA 26A", "Credit cost 27E", "NNPA fall"])
appendix("C. Growth, FY26A to FY28E", NAMES[8:11], [p1, p1, p1], ["Advances", "NII", "PAT"])
appendix("D. Balance sheet, FY26A", NAMES[11:13], [p1, x1], ["CRAR", "Leverage (x)"])
appendix("E. Valuation, FY27E", NAMES[13:16], [x1, lambda v: num(v, 1), lambda v: pct(v, 0)], ["P/ABV (x)", "P/E (x)", "Gap to fit"])
doc.save(OUT)
print("saved", OUT)
