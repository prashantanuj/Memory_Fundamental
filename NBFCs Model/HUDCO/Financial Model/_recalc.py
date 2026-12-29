import sys, win32com.client as w
p = sys.argv[1]
x = w.DispatchEx("Excel.Application"); x.Visible = False; x.DisplayAlerts = False
wb = x.Workbooks.Open(p); x.CalculateFull(); wb.Save(); wb.Close(); x.Quit()
print("recalc ok")
