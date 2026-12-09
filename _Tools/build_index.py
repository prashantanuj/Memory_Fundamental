"""Rebuilds "AI Work Index.xlsx": one row per company with links to this quarter's files.
Run "Refresh Index.bat" (same folder) after adding files. Nothing else is changed."""
import datetime
import hashlib
import os
import re
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "AI Work Index.xlsx")
RESULTS = "Banks Investor Presentation & Results"

BANK_MODELS = {
    "PSB": {
        "Bank of Baroda": "BOB - 2016.xlsx", "Bank of India": "BoI - 2016.xlsx",
        "Bank of Maharashtra": "Bank of Maharashtra Model.xlsm", "Canara Bank": "Canara - 2016.xlsx",
        "Central Bank of India": "Central Bank of India Model.xlsm", "Indian Bank": "Indian Bank Model.xlsm",
        "PNB": "PNB - 2016.xlsx", "SBI": "SBI Standalone -2016new.xlsx", "Union Bank of India": "UBI - Model.xlsx",
    },
    "Private bank": {
        "Axis Bank": "Axis Bank - 2016.xlsx", "Bandhan Bank": "Bandhan Bank - Model.xlsm",
        "City Union Bank": "City Union  Bank - Model - 2016-new.xlsm", "DCB Bank": "DCB Bank Model.xlsm",
        "Federal Bank": "Federal Bank - Model.xlsx", "HDFC Bank": "HDFC Bank -Model- 2016.xlsx",
        "ICICI Bank": "ICICI Bank - Model.xls", "IndusInd Bank": "IndusInd  Bank - Model.xlsm",
        "Karnataka Bank": "Karnataka Bank - Model - new.xlsm",
        "Karur Vysya Bank": "Karur Vysya  Bank - Model - 2016-new.xlsx", "Kotak Mahindra Bank": "Kotak Bank - Model.xls",
        "RBL Bank": "RBL - Model New.xlsx", "Tamilnad Merchantile Bank": "Tamilnad  Mercantile Bank.xlsm",
        "Yes Bank": "Yes Bank -  2016.xlsm", "South Indian Bank": "south indian Bank - Model - 2016-new.xlsx",
    },
    "Small finance bank": {
        "Equitas Small Finance Bank": "Equitas Small Finance Bank - Model.xlsm",
        "Jana Small Finance Bank": "Jana Small Finance Bank - Model.xlsm",
        "Ujjivan SFB": "Ujjivan Small Finance Bank - Model New.xlsm",
        "Utkarsh Small Finance Bank": "Utkarsh Small Finance Bank - Model.xlsm",
    },
}
BANK_DIR = {"PSB": "PSB Model", "Private bank": "Private Banks Model", "Small finance bank": "Small Finance Bank Model"}
# NBFC models that do not sit in "<company>\Financial Model\"
NBFC_MODELS = {
    "Canfin Home Finance": r"Canfin Home Finance\CanFin Home Finance- Model.xlsm",
    "LIC HSG": r"LIC HSG\LIC HSG- 2016 New.xlsx",
    "Repco HFL": r"Repco HFL\Repco Home Finance- Model.xlsm",
    "Sammaan Capital Ltd": r"Sammaan Capital Ltd\Sammaan Capital - New Financial Model v2.xlsx",
}
# name used at the start of transcript and annual-report file names, where it differs from the folder name
ALIAS = {
    "Aptus Value Housing Finance Ltd": "Aptus Value", "Canfin Home Finance": "Can Fin",
    "Capri Global Capital Ltd": "Capri Global", "Cholamandalam Investment & Finance Company Ltd": "Cholamandalam",
    "HDB Financial Services Ltd": "HDB", "Home First Finance Company India Ltd": "Home First",
    "India Shelter Finance Corporation Ltd": "India Shelter", "LIC HSG": "LIC Housing", "Manappuram Finance": "Manappuram",
    "Northern Arc Capital Ltd": "Northern A", "PNB": "Punjab National", "Repco HFL": "Repco", "SBI": "State Bank",
    "Tamilnad Merchantile Bank": "Tamilnad Mercantile", "Ujjivan SFB": "Ujjivan",
    "Mahindra & Mahindra Financial Services Ltd": "Mahindra", "Utkarsh Small Finance Bank": "Utkarsh",
}
AR_ALIAS = {"Mahindra": "M&M", "Shriram Finance": "Sriram", "LIC Housing": "LIC Housing"}


def p(*parts):
    return os.path.join(ROOT, *parts)


def listing(*parts):
    d = p(*parts)
    return sorted(os.listdir(d)) if os.path.isdir(d) else []


def digest(path):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def modified(path):
    return datetime.datetime.fromtimestamp(os.path.getmtime(path))


def quarter_key(name):
    m = re.fullmatch(r"Q([1-4])FY(\d\d)", name)
    return (int(m[2]), int(m[1])) if m else None


def newest(paths):
    return max(paths, key=os.path.getmtime) if paths else None


def link(cell, path, text=None):
    if not path or not os.path.exists(path):
        cell.value = "-"
        cell.font = Font(color="999999")
        return
    cell.value = text or os.path.basename(path)
    cell.hyperlink = os.path.relpath(path, ROOT)
    cell.font = Font(color="0563C1", underline="single")


def header(ws, titles, widths, row=1):
    for i, (t, w) in enumerate(zip(titles, widths), 1):
        c = ws.cell(row, i, t)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = w


def main():
    quarters = sorted((q for q in listing(RESULTS) if quarter_key(q)), key=quarter_key)
    quarter = sys.argv[1] if len(sys.argv) > 1 else quarters[-1]
    companies = [c for c in listing(RESULTS, quarter) if os.path.isdir(p(RESULTS, quarter, c))]
    calls_dir = next((d for d in listing("Con Call Transcript") if d.startswith(quarter)), None)
    calls = listing("Con Call Transcript", calls_dir) if calls_dir else []
    fy = "FY" + str(quarter_key(quarter)[0] - 1)
    AR_DIRS = ["Annual Report Banks & NBFCs", "Annual Report Financial Services"]
    reports = [(d, f) for d in AR_DIRS for f in listing(d, fy)]

    rows = []
    for company in companies:
        group = next((g for g, m in BANK_MODELS.items() if company in m), "NBFC")
        if group == "NBFC":
            if company in NBFC_MODELS:
                model = p("NBFCs Model", NBFC_MODELS[company])
            else:
                fm = [p("NBFCs Model", company, "Financial Model", f)
                      for f in listing("NBFCs Model", company, "Financial Model")
                      if f.lower().endswith((".xlsx", ".xlsm", ".xls")) and not f.startswith("~$")]
                model = newest(fm)
            subfolder = "NBFCs"
        else:
            model = p("Banks Model", BANK_DIR[group], BANK_MODELS[group][company])
            subfolder = "Small Finance Banks" if group == "Small finance bank" else "Banks"
        work = p("Result Update", quarter + " Result Update", subfolder, company)
        work_files = [os.path.join(work, f) for f in (os.listdir(work) if os.path.isdir(work) else [])
                      if not f.startswith("~$") and os.path.isfile(os.path.join(work, f))]
        model_ok = bool(model) and os.path.exists(model)
        copy, state = None, ""
        if model_ok:
            norm = lambda s: re.sub(r"[^a-z]", "", os.path.splitext(os.path.basename(s))[0].lower())
            copy = next((f for f in work_files if norm(f) == norm(model)
                         and f.lower().endswith((".xlsx", ".xlsm", ".xls"))), None)
            if copy:
                if digest(copy) == digest(model):
                    state = "Same"
                else:
                    gap = (modified(copy) - modified(model)).total_seconds()
                    state = "DIFFERENT - " + ("same save time" if abs(gap) < 60 else
                                              "newer: working copy" if gap > 0 else "newer: main model")
        writeups = [f for f in work_files if f.lower().endswith((".docx", ".doc"))]
        is_call = lambda f: bool(re.search(r"concall|con call|key takeaways", os.path.basename(f), re.I))
        ru = newest([f for f in writeups if not is_call(f) and
                     re.search(r"RU|[Rr]esult [Uu]pdate|[Ff]irst [Cc]ut|[Ww]rite[ -]?[Uu]p", os.path.basename(f))])
        concall = newest([f for f in writeups if is_call(f)])
        alias = ALIAS.get(company, re.sub(r"\s+Ltd$", "", company))
        mine = [f for f in calls if f.lower().startswith(alias.lower())]
        transcript = next((f for f in mine if "summary" not in f.lower()), None)
        summary = next((f for f in mine if "summary" in f.lower()), None)
        ar_alias = AR_ALIAS.get(alias, alias)
        report = next((r for r in reports if r[1].lower().startswith(ar_alias.lower())), None)
        rows.append(dict(group=group, company=company, model=model if model_ok else None, copy=copy, state=state, ru=ru,
                         concall=concall, work=work, results=p(RESULTS, quarter, company),
                         transcript=transcript and p("Con Call Transcript", calls_dir, transcript),
                         summary=summary and p("Con Call Transcript", calls_dir, summary),
                         report=report and p(report[0], fy, report[1])))

    order = {"PSB": 0, "Private bank": 1, "Small finance bank": 2, "NBFC": 3}
    rows.sort(key=lambda r: (order[r["group"]], r["company"].lower()))

    wb = Workbook()
    ws = wb.active
    ws.title = "Companies"
    ws["A1"] = f"{quarter} company index  (refreshed {datetime.datetime.now():%d-%b-%Y %H:%M})"
    ws["A1"].font = Font(bold=True, size=14)
    titles = ["Group", "Company", "Main model", "Model saved", "Results folder", "Transcript", "Call summary",
              "Work folder", "Result write-up", "Concall note", "Working copy of model", "Copy vs main", f"Annual report {fy}"]
    header(ws, titles, [17, 38, 11, 13, 9, 11, 11, 9, 13, 13, 13, 30, 13], row=2)
    for n, r in enumerate(rows, 3):
        ws.cell(n, 1, r["group"])
        ws.cell(n, 2, r["company"])
        link(ws.cell(n, 3), r["model"], "Open")
        if r["model"]:
            ws.cell(n, 4, modified(r["model"])).number_format = "dd-mmm-yy"
        for col, key, text in [(5, "results", "Folder"), (6, "transcript", "Open"), (7, "summary", "Open"),
                               (8, "work", "Folder"), (9, "ru", "Open"), (10, "concall", "Open"),
                               (11, "copy", "Open"), (13, "report", "Open")]:
            link(ws.cell(n, col), r[key], text)
        c = ws.cell(n, 12, r["state"])
        if r["state"].startswith("DIFFERENT"):
            c.font = Font(bold=True, color="C00000")
            c.fill = PatternFill("solid", fgColor="FDE9E7")
    ws.freeze_panes = "C3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(titles))}{len(rows) + 2}"

    q = wb.create_sheet("Quick links")
    header(q, ["What", "Open"], [46, 70])
    briefs = [p("Morning Meeting Notes", f) for f in listing("Morning Meeting Notes") if f.startswith("BFSI Morning Briefing")]
    decks = []
    for d, _, fs in os.walk(p("Banking Industry Data", "3 Monthly Reports")):
        decks += [os.path.join(d, f) for f in fs if f.lower().endswith(".pdf")]
    items = [
        ("Valuation estimates (banks and NBFCs)", p("Valuation Update", "Banks and NBFC Valuation Estimates.xlsx")),
        (f"{quarter} result calendar", p("Result Update", quarter + " Result Update", quarter + " Result Calendar - Banks and NBFCs.docx")),
        (f"{quarter} bank model status", p("Result Update", quarter + " Result Update", quarter + " Bank Model Update Status.docx")),
        (f"{quarter} NBFC model status", p("Result Update", quarter + " Result Update", quarter + " NBFC Model Update Status.docx")),
        ("Bank-wise quarterly performance", p("Result Review", "Bank Wise Quartely Performance.xlsx")),
        ("Banks estimate update", p("Result Review", "Banks Estimate Update post Q1FY27 Result.xlsx")),
        ("Review sheet - all banks", p("Result Review", "Review sheet - All Banks.xlsx")),
        ("Latest morning briefing", max(briefs) if briefs else None),
        ("Industry data: fortnightly credit and deposits", p("Banking Industry Data", "1 Master Workbooks", "SCB Fortnightly data.xlsx")),
        ("Industry data: sector credit", p("Banking Industry Data", "1 Master Workbooks", "Gross Bank Credit by Major Sectors.xlsx")),
        ("Industry data: lending and deposit rates", p("Banking Industry Data", "1 Master Workbooks", "Banks MCLR.xlsx")),
        ("Latest monthly banking trend report (PDF)", newest(decks)),
        ("Folder: results and presentations, " + quarter, p(RESULTS, quarter)),
        ("Folder: concall transcripts, " + quarter, calls_dir and p("Con Call Transcript", calls_dir)),
        ("Folder: result update work, " + quarter, p("Result Update", quarter + " Result Update")),
        ("Folder: bank models", p("Banks Model")), ("Folder: NBFC models", p("NBFCs Model")),
        ("Folder: financial services models (insurers, brokers)", p("Financial Services Model")),
        ("Folder: financial services results and presentations", p("Financial Services Investor Presentation & Results")),
        ("Folder: morning notes", p("Morning Meeting Notes")), ("Folder: one pagers", p("One Pager Note")),
        ("Folder: research work", p("Misc Research Work")), ("How the folders are arranged (README)", p("README.md")),
    ]
    for n, (what, path) in enumerate(items, 2):
        q.cell(n, 1, what)
        link(q.cell(n, 2), path)

    try:
        wb.save(OUT)
    except PermissionError:
        sys.exit("Close 'AI Work Index.xlsx' in Excel and run again.")
    diff = [r["company"] for r in rows if r["state"].startswith("DIFFERENT")]
    print(f"{quarter}: {len(rows)} companies written to {OUT}")
    print("models with two different copies:", ", ".join(diff) or "none")
    for key, label in [("model", "no model"), ("transcript", "no transcript"), ("ru", "no write-up")]:
        print(f"{label}:", ", ".join(r["company"] for r in rows if not r[key]) or "none")


if __name__ == "__main__":
    main()
