"""Recalculate the workbook in a separate Excel instance and print the results."""
import os, win32com.client as w
p = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "PSU Bank Pension Sensitivity v2.xlsx")
x = w.DispatchEx("Excel.Application"); x.Visible = False; x.DisplayAlerts = False
try:
    wb = x.Workbooks.Open(p); x.CalculateFull()
    bad = [(s.Name, c.Address, c.Text) for s in wb.Worksheets for c in s.UsedRange if str(c.Text).startswith("#")]
    print("errors:", bad[:10])
    i = wb.Worksheets("Inputs"); print("keys", i.Range("B11").Value, "|", i.Range("B12").Value)
    for name in ("Mid Case", "Low Case", "High Case"):
        s = wb.Worksheets(name); print("==", name)
        for r in range(6, 30):
            v = [s.Cells(r, c).Text for c in range(1, 12)]
            if v[0]: print(" | ".join(v))
    m = wb.Worksheets("Maharashtra Pension"); print([m.Range(a).Text for a in ("B11","C11","B18","C18","B20","B23","B24")])
    wb.Worksheets(1).Activate(); wb.Save(); wb.Close(False)
finally:
    x.Quit()
