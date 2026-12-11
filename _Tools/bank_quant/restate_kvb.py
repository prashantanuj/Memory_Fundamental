"""One-off: restate KVB FY24A-FY25A EPS and Adj BVPS for the 1:5 bonus (Aug-2025).
Edits a scratch copy through Excel (keeps the linked stock cells), checks, then copies back."""
import os, shutil, sys, zipfile
import win32com.client as w

LIVE = r"D:\AI Work\Valuation Update\Banks and NBFC Valuation Estimates.xlsx"
WORK = sys.argv[1]
assert not os.path.exists(os.path.join(os.path.dirname(LIVE), "~$" + os.path.basename(LIVE))), "file is open"
shutil.copy2(LIVE, WORK)
before = os.path.getmtime(LIVE)

def rich(p):
    return sorted(n for n in zipfile.ZipFile(p).namelist() if "richdata" in n.lower())

def snap(wb):
    return {(s.Name, c.Address): c.Formula for s in wb.Worksheets for c in s.UsedRange.Cells}

xl = w.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
try:
    wb = xl.Workbooks.Open(WORK, UpdateLinks=0)
    s = wb.Worksheets("Banks")
    row = next(r for r in range(6, 40) if s.Cells(r, 2).Value == "Karur Vysya Bank")
    head = {s.Cells(3, c).Value: c for c in range(13, 140) if s.Cells(3, c).Value}
    old = snap(wb)
    for block in ("EPS", "Adj BVPS"):
        for i, yr in enumerate(("FY24A", "FY25A")):
            cell = s.Cells(row, head[block] + i)
            assert s.Cells(4, head[block] + i).Value == yr and not cell.HasFormula
            v = cell.Value
            cell.Value = v / 1.2
            print(block, yr, cell.Address, round(v, 2), "->", round(v / 1.2, 2))
    note = next(c for c in s.Range("B38:B41").Cells if str(c.Value).startswith("Notes:"))
    note.Value = note.Value + " Karur Vysya Bank FY24A-FY25A EPS and Adj BVPS are restated for the 1:5 bonus."
    xl.Calculate()
    new = snap(wb)
    print("changed cells:", sorted(k[1] for k in new if new[k] != old.get(k)))
    for block in ("EPS", "Adj BVPS", "Price to Adj BVPS"):
        print(block, [s.Cells(row, head[block] + i).Text for i in range(5)])
    wb.Save()
    wb.Close(False)
finally:
    xl.Quit()
assert rich(WORK) == rich(LIVE), "stock data parts differ"
assert os.path.getmtime(LIVE) == before, "live file changed meanwhile"
shutil.copy2(WORK, LIVE)
print("saved")
