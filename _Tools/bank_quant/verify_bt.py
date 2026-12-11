"""Recalculate the back-test in Excel, check errors and print the Summary."""
import win32com.client as w

PATH = r"D:\AI Work\Misc Research Work\Bank Quant Model\Bank Quant Backtest.xlsx"
xl = w.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
try:
    wb = xl.Workbooks.Open(PATH)
    xl.CalculateFullRebuild()
    for ws in wb.Worksheets:
        try:
            n = ws.UsedRange.SpecialCells(-4123, 16).Count
        except Exception:
            n = 0
        print(ws.Name, "formula errors:", n)
    s = wb.Worksheets("Summary")
    for r in range(3, 33):
        t = [str(s.Cells(r, c).Text) for c in range(1, 11)]
        if any(t):
            print(" | ".join(t))
    s.Activate()
    wb.Save()
    wb.Close()
finally:
    xl.Quit()
