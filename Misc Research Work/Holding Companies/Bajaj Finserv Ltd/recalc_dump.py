import win32com.client, sys, os, json
p=r"D:\AI Work\Misc Research Work\Holding Companies\Bajaj Finserv Ltd\Bajaj Finserv - Holdco Model.xlsx"
xl=win32com.client.DispatchEx("Excel.Application"); xl.Visible=False; xl.DisplayAlerts=False
wb=xl.Workbooks.Open(p); xl.CalculateFull()
errs=[]
for ws in wb.Worksheets:
    ur=ws.UsedRange
    for row in ur.Rows:
        for c in row.Cells:
            v=c.Value
            if isinstance(v,int) and v<0 and str(c.Text).startswith('#'): errs.append((ws.Name,c.Address))
            if c.Text.startswith('#'): errs.append((ws.Name,c.Address,c.Text))
print("errors:",errs[:20])
want=sys.argv[1:] 
for n in want:
    ws=wb.Worksheets(n); ur=ws.UsedRange
    print("==",n)
    for r in range(1,ur.Rows.Count+1):
        vals=[ws.Cells(r,c).Text for c in range(1,9)]
        if any(vals): print(r,[v[:44] for v in vals])
wb.Save(); wb.Close(False); xl.Quit()
