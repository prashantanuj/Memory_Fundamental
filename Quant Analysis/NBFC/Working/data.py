"""Shared figures and helpers for the two NBFC reports (exec'd by report.py and house_report.py)."""
import datetime as dt
import openpyxl

FOLDER = r"D:\AI Work\Quant Analysis\NBFC"
m = openpyxl.load_workbook(FOLDER + r"\NBFC Quant Model.xlsx", data_only=True)
if str(m["Dashboard"]["C4"].value).startswith("CMP"):  # live price column, not part of the report tables
    m["Dashboard"].delete_cols(3)
b = openpyxl.load_workbook(FOLDER + r"\NBFC Quant Backtest.xlsx", data_only=True)
N = 31

def rows_of(ws, head_row, n, cols):
    head = [ws.cell(head_row, c).value for c in range(1, cols + 1)]
    return [dict(zip(head, [ws.cell(r, c).value for c in range(1, cols + 1)]))
            for r in range(head_row + 1, head_row + 1 + n)]

dash = rows_of(m["Dashboard"], 4, N, 18)
metrics = rows_of(m["Metrics"], 4, N, 18)
NAMES = [k for k in metrics[0] if k not in ("Company", "Group")]
assert len(NAMES) == 16
PILLARS = ["Profitability", "Asset quality", "Growth", "Balance sheet", "Valuation"]
weights = [[m["Weights"].cell(r, c).value for c in range(1, 7)] for r in range(5, 10)]
W_ = {w[0]: w[1] for w in weights}
peer_mode, cap = m["Weights"]["B12"].value, m["Weights"]["B13"].value
slope, icpt, r2 = (m["Valuation Fit"][f"J{i}"].value for i in (4, 5, 6))
data_ws = m["Data"]
CMP = {data_ws.cell(r, 1).value: data_ws.cell(r, 2).value for r in range(5, 5 + N)}
DB = {d["Company"]: d for d in dash}

sm = b["Summary"]
summary = [[sm.cell(r, c).value for c in range(1, 11)] for r in range(6, 17)]
ew_total, ew_pa = sm["E17"].value, sm["G17"].value
by_year = [[sm.cell(r, c).value for c in range(1, 5)] for r in range(21, 32)]
mo = [list(r) for r in b["Monthly"].iter_rows(min_row=5, values_only=True) if r[0]]
panel = [r for r in b["Panel"].iter_rows(min_row=5, values_only=True) if r[0]]
end = mo[-1][0]
S_ = {s[0]: s for s in summary}
YR = {y[0]: y for y in by_year}
dflt, alln = S_["Default"], S_["Default, all NBFCs"]

first = {}
for row in panel:
    when = row[0]
    key = 2024 if when <= dt.datetime(2025, 6, 30) else 2025 if when <= dt.datetime(2026, 6, 30) else 2026
    first.setdefault(key, when)
ranked = {y: sorted((r for r in panel if r[0] == first[y]), key=lambda r: -r[4]) for y in first}
COUNT = {y: len(v) for y, v in ranked.items()}
consistent = [y[0] for y in by_year if all(v > 0 for v in y[1:4])]
best_t = max(abs(s[2]) for s in summary)

pct = lambda v, d=1: "-" if not isinstance(v, (int, float)) else f"{v*100:.{d}f}%"
pc = lambda v, d=1: "n.a." if not isinstance(v, (int, float)) else f"{v*100:.{d}f}"
num = lambda v, d=2: "-" if not isinstance(v, (int, float)) else f"{v:.{d}f}"

MEASURES = {
    "RoA FY27E": ("Profit after tax / average assets", "FY27 estimate", "Higher"),
    "RoE FY27E": ("Profit after tax / average equity", "FY27 estimate", "Higher"),
    "NIM FY27E": ("Net interest margin", "FY27 estimate", "Higher"),
    "Cost/Income FY27E": ("Operating cost / total net income", "FY27 estimate", "Lower"),
    "Opex/Assets FY27E": ("Operating cost / average assets", "FY27 estimate", "Lower"),
    "NNPA FY26A": ("Net non-performing assets / net advances", "FY26 actual", "Lower"),
    "Credit cost FY27E": ("Provisions for bad loans relative to the loan book", "FY27 estimate", "Lower"),
    "NNPA fall FY24-26": ("Net NPA in FY24 less net NPA in FY26", "Two-year change", "Higher"),
    "Advances CAGR FY26-28E": ("Compound annual growth in net advances", "FY26A to FY28E", "Higher"),
    "NII CAGR FY26-28E": ("Compound annual growth in net interest income", "FY26A to FY28E", "Higher"),
    "PAT CAGR FY26-28E": ("Compound annual growth in profit after tax", "FY26A to FY28E", "Higher"),
    "CRAR FY26A": ("Capital adequacy ratio", "FY26 actual", "Higher"),
    "Leverage FY26A": ("RoE / RoA: assets carried per rupee of equity", "FY26 actual", "Lower"),
    "P/ABV FY27E": ("Price / adjusted book value per share", "Price over FY27 estimate", "Lower"),
    "P/E FY27E": ("Price / earnings per share", "Price over FY27 estimate", "Lower"),
    "P/ABV gap to RoE fit": ("Actual P/ABV against the P/ABV its RoE implies", "FY27 estimate", "Lower")}
PILLAR_OF = {n: PILLARS[0 if i < 5 else 1 if i < 8 else 2 if i < 11 else 3 if i < 13 else 4]
             for i, n in enumerate(NAMES)}
assert list(MEASURES) == NAMES, NAMES
