"""Link every current market price in the quant workbooks to a live Excel stock cell (=X.Price).
The stock cells are copied from the valuation file, so both show the same security.
usage: live_prices.py [workbook ...]   (no argument = all four). Safe to run again."""
import os, shutil, sys, tempfile
import win32com.client as w

ROOT = r"D:\AI Work"
VAL = ROOT + r"\Valuation Update\Banks and NBFC Valuation Estimates.xlsx"
Q = ROOT + r"\Quant Analysis"
BOOKS = {Q + r"\Banks\Bank Quant Model.xlsx": "Banks",
         Q + r"\Banks\Bank Quant Screen_Data and Charts.xlsx": "Banks",
         Q + r"\NBFC\NBFC Quant Model.xlsx": "NBFCs",
         Q + r"\NBFC\NBFC Quant Screen_Data and Charts.xlsx": "NBFCs"}

targets = [os.path.abspath(p) for p in sys.argv[1:]] or list(BOOKS)
for p in targets:
    assert not os.path.exists(os.path.join(os.path.dirname(p), "~$" + os.path.basename(p))), p + " is open"
src_copy = os.path.join(tempfile.mkdtemp(), "valuation.xlsx")
shutil.copy2(VAL, src_copy)

xl = w.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
try:
    val = xl.Workbooks.Open(src_copy, UpdateLinks=0, ReadOnly=True)
    stock = {}
    for tab in ("Banks", "NBFCs"):
        s = val.Worksheets(tab)
        stock[tab] = {s.Cells(r, 2).Value: s.Cells(r, 4) for r in range(5, 60)
                      if isinstance(s.Cells(r, 1).Value, float)}

    for path in targets:
        wb = xl.Workbooks.Open(path, UpdateLinks=0)
        tab = BOOKS[path]
        done = 0
        if path.endswith("Model.xlsx"):
            data = wb.Worksheets("Data")
            # stock cells go in the first free column on the right, so no existing column moves
            c = 4
            while data.Cells(4, c).Value not in (None, "Stock (live)"):
                c += 1
            if data.Cells(4, c).Value is None:
                data.Cells(4, 3).Copy()
                data.Cells(4, c).PasteSpecial(-4122)
                data.Cells(4, c).Value = "Stock (live)"
                data.Columns(c).ColumnWidth = 34
            col = data.Cells(1, c).Address.split("$")[1]
            r = 5
            while data.Cells(r, 1).Value:
                name = data.Cells(r, 1).Value
                stock[tab][name].Copy(data.Cells(r, c))
                data.Cells(r, c).Font.Size = 9
                data.Cells(r, 3).Formula = f"={col}{r}.Price"
                data.Cells(r, 3).Font.Color = 0
                done += 1
                r += 1
            data.Range("A2").Value = ("Ratios: snapshot of the valuation file (our estimates). "
                                      f"CMP is live from the stock cell in column {col}.")
            meth = wb.Worksheets("Method").UsedRange.Find("CMP is")
            if meth is not None:
                meth.Value = (f"CMP is live (Data column {col} stock cell). Scores and ranks recalculate with it; "
                              "if prices look old, use Data > Refresh All.")
            # show the live price beside the ranking (T is the hidden helper column)
            dash = wb.Worksheets("Dashboard")
            dash.Range("C4").Copy()
            dash.Range("S4").PasteSpecial(-4122)   # formats only
            dash.Range("S4").Value = "CMP (Rs, live)"
            dash.Columns(19).ColumnWidth = 12
            r = 5
            while dash.Cells(r, 2).Value:
                dash.Cells(r, 19).Formula = f"=INDEX(Data!$C$5:$C${4 + done},$T{r})"
                dash.Cells(r, 19).NumberFormat = "#,##0.00"
                dash.Cells(r, 19).Font.Size = 9
                r += 1
            dash.Activate()
        else:                                     # exhibit workbook behind the report
            for ws in wb.Worksheets:
                hdr = [ws.Cells(4, c).Value for c in range(1, 12)]
                if not any(str(h).startswith("CMP") for h in hdr):
                    continue
                cmp_c = next(i for i, h in enumerate(hdr, 1) if str(h).startswith("CMP"))
                tp_c = next(i for i, h in enumerate(hdr, 1) if str(h).startswith("Target"))
                up_c = next(i for i, h in enumerate(hdr, 1) if str(h).startswith("Upside"))
                new_c = next(i for i, h in enumerate(hdr, 1) if h is None or h == "Stock (live)")
                ws.Cells(4, new_c).Value = "Stock (live)"
                ws.Columns(new_c).ColumnWidth = 34
                r = 5
                while ws.Cells(r, 1).Value in stock[tab]:
                    stock[tab][ws.Cells(r, 1).Value].Copy(ws.Cells(r, new_c))
                    at = lambda c: ws.Cells(r, c).Address.replace("$", "")
                    ws.Cells(r, cmp_c).Formula = f"={at(new_c)}.Price"
                    ws.Cells(r, cmp_c).NumberFormat = "#,##0.00"
                    ws.Cells(r, up_c).Formula = f'=IFERROR(({at(tp_c)}+0)/{at(cmp_c)}*100-100,"")'
                    # target was written as text such as "1,795"
                    t = ws.Cells(r, tp_c).Value
                    if isinstance(t, str):
                        ws.Cells(r, tp_c).Value = float(t.replace(",", ""))
                    ws.Cells(r, up_c).NumberFormat = "0"
                    done += 1
                    r += 1
        if done:
            xl.CalculateFull()
            bad = [ws.Name + "!" + c.Address for ws in wb.Worksheets for c in ws.UsedRange.Cells
                   if str(c.Text).startswith("#") and set(str(c.Text)) != {"#"}]
            assert not bad, (path, bad[:10])
            wb.Save()
        print(os.path.basename(path), "prices linked:", done, "errors: 0")
        wb.Close(False)
    val.Close(False)
finally:
    xl.Quit()
