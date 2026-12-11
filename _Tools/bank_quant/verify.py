"""Recalculate in Excel, report errors and print the ranking."""
import win32com.client as w

PATH = r"D:\AI Work\Misc Research Work\Bank Quant Model\Bank Quant Model.xlsx"
xl = w.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
try:
    wb = xl.Workbooks.Open(PATH)
    xl.CalculateFullRebuild()
    for ws in wb.Worksheets:
        bad = [c.Address for c in ws.UsedRange.Cells if str(c.Text).startswith("#")]
        print(ws.Name, "errors:", len(bad), bad[:8])
    d = wb.Worksheets("Dashboard")
    def dump():
        for r in range(5, 35):
            print(" | ".join(str(d.Cells(r, c).Text) for c in range(1, 19)))
    dump()
    f = wb.Worksheets("Valuation Fit")
    print("slope/int/r2/n", [f.Range(f"J{i}").Value for i in range(4, 8)])
    wt = wb.Worksheets("Weights")
    wt.Range("B12").Value = "Own group"
    xl.CalculateFull()
    print("OWN GROUP")
    for r in range(5, 35):
        print(r - 4, d.Cells(r, 2).Text, d.Cells(r, 3).Text, d.Cells(r, 4).Text)
    wt.Range("B12").Value = "All banks"
    xl.CalculateFull()
    d.Activate()
    wb.Save()
    wb.Close()
finally:
    xl.Quit()
