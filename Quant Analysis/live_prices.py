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

HEAD = "CMP (\u20b9)"


def move(ws, prefix, to):
    """Move the column whose row-4 header starts with prefix to position `to`; formulas follow."""
    c = next(c for c in range(1, 40) if str(ws.Cells(4, c).Value or "").startswith(prefix))
    if c != to:
        ws.Columns(c).Cut()
        ws.Columns(to).Insert()


def place_stock(ws):
    """Make column 3 the stock-cell column, creating it if needed."""
    if any(ws.Cells(4, c).Value == "Stock (live)" for c in range(1, 40)):
        move(ws, "Stock (live)", 3)
    else:
        ws.Columns(3).Insert()
        ws.Cells(4, 2).Copy()
        ws.Cells(4, 3).PasteSpecial(-4122)
        ws.Cells(4, 3).Value = "Stock (live)"
    ws.Columns(3).ColumnWidth = 34


def freeze(xl, ws):
    """Freeze below the header row and after the CMP column."""
    ws.Activate()
    win = xl.ActiveWindow
    win.FreezePanes = False
    win.ScrollRow = 1
    win.ScrollColumn = 1
    win.SplitRow = 4
    win.SplitColumn = 3
    win.FreezePanes = True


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
            # Data tab: name | CMP | stock cell (hidden) | everything else
            data = wb.Worksheets("Data")
            move(data, "CMP", 2)
            place_stock(data)
            r = 5
            while data.Cells(r, 1).Value:
                stock[tab][data.Cells(r, 1).Value].Copy(data.Cells(r, 3))
                data.Cells(r, 3).Font.Size = 9
                data.Cells(r, 2).Formula = f"=C{r}.Price"
                data.Cells(r, 2).Font.Color = 0
                data.Cells(r, 2).NumberFormat = "#,##0.00"
                done += 1
                r += 1
            last = 4 + done
            data.Range("B4").Value = HEAD
            data.Columns(2).ColumnWidth = 11
            data.Columns(3).Hidden = True
            data.Range("A2").Value = ("Ratios: snapshot of the valuation file (our estimates). "
                                      "CMP is live from a stock cell in hidden column C.")
            meth = wb.Worksheets("Method").UsedRange.Find("CMP is")
            if meth is not None:
                meth.Value = ("CMP is live (stock cell in hidden column C of the Data tab). Scores and ranks "
                              "recalculate with it; if prices look old, use Data > Refresh All.")
            freeze(xl, data)

            # Dashboard: Rank | name | CMP | everything else
            dash = wb.Worksheets("Dashboard")
            for c in range(30, 2, -1):
                if str(dash.Cells(4, c).Value or "").startswith("CMP"):
                    dash.Columns(c).Delete()
            dash.Columns(3).Insert()
            dash.Range("B4").Copy()
            dash.Range("C4").PasteSpecial(-4122)          # formats only
            dash.Range(f"B5:B{last}").Copy()
            dash.Range(f"C5:C{last}").PasteSpecial(-4122)
            dash.Range("C4").Value = HEAD
            dash.Range(f"C5:C{last}").Formula = (
                f"=INDEX(Data!$B$5:$B${last},MATCH($B5,Data!$A$5:$A${last},0))")
            dash.Range(f"C5:C{last}").NumberFormat = "#,##0.00"
            dash.Range(f"C4:C{last}").HorizontalAlignment = -4152   # right
            dash.Columns(3).ColumnWidth = 11
            freeze(xl, dash)                               # Dashboard stays the active tab
        else:                                              # exhibit workbook behind the report
            for ws in wb.Worksheets:
                if not any(str(ws.Cells(4, c).Value or "").startswith("CMP") for c in range(1, 12)):
                    continue
                first = wb.ActiveSheet.Name
                move(ws, "CMP", 2)
                place_stock(ws)
                col = {str(ws.Cells(4, c).Value).split(" ")[0]: c for c in range(1, 12) if ws.Cells(4, c).Value}
                r = 5
                while ws.Cells(r, 1).Value in stock[tab]:
                    stock[tab][ws.Cells(r, 1).Value].Copy(ws.Cells(r, 3))
                    at = lambda c: ws.Cells(r, c).Address.replace("$", "")
                    ws.Cells(r, 2).Formula = f"=C{r}.Price"
                    ws.Cells(r, 2).NumberFormat = "#,##0.00"
                    t = ws.Cells(r, col["Target"]).Value
                    if isinstance(t, str):                 # target was written as text such as "1,795"
                        ws.Cells(r, col["Target"]).Value = float(t.replace(",", ""))
                    ws.Cells(r, col["Upside"]).Formula = f'=IFERROR({at(col["Target"])}/{at(2)}*100-100,"")'
                    ws.Cells(r, col["Upside"]).NumberFormat = "0"
                    done += 1
                    r += 1
                ws.Columns(3).Hidden = True
                freeze(xl, ws)
                wb.Worksheets(first).Activate()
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
