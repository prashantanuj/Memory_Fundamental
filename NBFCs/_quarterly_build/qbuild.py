"""Spec-driven builder for the deep Quarterly tab (columns B..F = Q1FY26..Q1FY27).
Formula tokens: [key] same column, [key@p] previous column, [key@y] column B (YoY base, used in F only).
"""
import re, os, sys
import win32com.client, pythoncom

N = int(os.environ.get("QN", "5"))   # 5 = Q1FY26..Q1FY27 (house default); 6 adds Q2FY27
QTRS = ["Q1FY26", "Q2FY26", "Q3FY26", "Q4FY26", "Q1FY27", "Q2FY27"][:N]
COLS = "BCDEFG"[:N]
LASTC = COLS[-1]
FMT = {
    "n0": '#,##0;\\(#,##0\\);"-"',
    "n1": '#,##0.0;\\(#,##0.0\\);"-"',
    "n2": '#,##0.00;\\(#,##0.00\\);"-"',
    "p1": '0.0%;\\(0.0%\\);"-"',
    "p2": '0.00%;\\(0.00%\\);"-"',
    "x2": '0.00"x"',
    "bp": '+0" bps";-0" bps";0" bps"',
    "g1": '0.0%;\\(0.0%\\);0.0%',
}
BLUE = 0xFF0000   # BGR for RGB(0,0,255)
NAVY = 0x784E1F   # RGB(31,78,120)
KEYFILL = 0xF2E1D9  # RGB(217,225,242)
SUBFILL = 0xF2F2F2
GREY = 0x808080


class Row:
    def __init__(self, kind, key=None, label="", vals=None, fmt="n1", bold=False, hl=False, div=None, indent=0):
        self.kind, self.key, self.label, self.vals, self.fmt = kind, key, label, vals, fmt
        self.bold, self.hl, self.div, self.indent = bold, hl, div, indent
        self.r = None


class Sheet:
    def __init__(self, title, unit):
        self.title, self.unit = title, unit
        self.rows = []
        self.keys = {}

    # ---- adders
    def section(self, t):
        self.rows.append(Row("sec", label=t))

    def sub(self, t):
        self.rows.append(Row("sub", label=t, bold=True))

    def blank(self):
        self.rows.append(Row("blank"))

    def note(self, t):
        self.rows.append(Row("note", label=t))

    def _add(self, row):
        self.rows.append(row)
        if row.key:
            if row.key in self.keys:
                raise ValueError("duplicate key: " + row.key)
            self.keys[row.key] = row
        return row

    def inp(self, key, label, vals, fmt="n1", bold=False, hl=False, div=None, indent=0):
        """hard-coded values from filings (blue). div -> written as =v/div so the source unit stays visible."""
        assert len(vals) == N, key
        return self._add(Row("inp", key, label, vals, fmt, bold, hl, div, indent))

    def calc(self, key, label, tmpl, fmt="n1", bold=False, hl=False, cols=None, indent=0):
        cols = cols or COLS
        vals = [tmpl if c in cols else None for c in COLS]
        return self._add(Row("calc", key, label, vals, fmt, bold, hl, None, indent))

    def qoq(self, key, label, src, fmt="g1", indent=1):
        return self.calc(key, label, f'=IFERROR([{src}]/[{src}@p]-1,"n.a.")', fmt, cols=COLS[1:], indent=indent)

    def yoy(self, key, label, src, fmt="g1", indent=1):
        return self.calc(key, label, f'=IFERROR([{src}]/[{src}@y]-1,"n.a.")', fmt, cols=COLS[4:], indent=indent)

    def bps(self, key, label, src, cols=None, indent=1):
        cols = cols or COLS[1:]
        return self.calc(key, label, f'=IFERROR(([{src}]-[{src}@p])*10000,"n.a.")', "bp", cols=cols, indent=indent)

    def bpsy(self, key, label, src, indent=1):
        return self.calc(key, label, f'=IFERROR(([{src}]-[{src}@y])*10000,"n.a.")', "bp", cols=COLS[4:], indent=indent)

    # ---- resolve + write
    def _formula(self, tmpl, ci):
        def rep(m):
            k, mod = m.group(1), m.group(2)
            if k not in self.keys:
                raise KeyError(k)
            r = self.keys[k].r
            if mod == "p":
                return f"{COLS[ci-1]}{r}"
            if mod == "y":
                return f"{COLS[ci-4]}{r}"
            return f"{COLS[ci]}{r}"
        return re.sub(r"\[([a-z0-9_]+)(?:@([py]))?\]", rep, tmpl)

    def write(self, path, carry_note=None, sheetname="Quarterly"):
        # assign rows
        r = 5
        for row in self.rows:
            row.r = r
            r += 1
        last = r - 1
        grid = []
        for row in self.rows:
            line = [row.label] + [None] * N
            if row.kind in ("inp", "calc"):
                for ci in range(N):
                    v = row.vals[ci]
                    if v is None:
                        if getattr(row, "nd", None) and row.nd[ci]:
                            line[ci + 1] = "n.d."
                        continue
                    if row.kind == "inp":
                        if isinstance(v, str):
                            line[ci + 1] = v if v.startswith("=") else v
                        elif row.div:
                            line[ci + 1] = f"={v}/{row.div}"
                        else:
                            line[ci + 1] = v
                    else:
                        line[ci + 1] = self._formula(v, ci)
            grid.append(line)
        pythoncom.CoInitialize()
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.ScreenUpdating = False
        wb = xl.Workbooks.Open(os.path.abspath(path))
        try:
            ws = wb.Worksheets(sheetname)
            ws.Cells.Clear()
            ws.Cells.Font.Name = "Arial"
            ws.Cells.Font.Size = 10
            ws.Columns("A").ColumnWidth = 74
            ws.Columns(f"B:{LASTC}").ColumnWidth = 13
            ws.Range("A1").Value = self.title
            ws.Range("A1").Font.Bold = True
            ws.Range("A1").Font.Size = 12
            ws.Range("A2").Value = ("Blue = hard-coded from filings/decks; black = formula; shaded bold = key lines. "
                                    f"QoQ from Q2FY26; YoY = {QTRS[4]} vs {QTRS[0]}" + (f" and {QTRS[5]} vs {QTRS[1]}" if N == 6 else "") + ". n.d. = not disclosed.")
            ws.Range("A2").Font.Italic = True
            ws.Range("A2").Font.Color = GREY
            ws.Range("A3").Value = self.unit
            for i, q in enumerate(QTRS):
                ws.Cells(3, 2 + i).Value = q
            h = ws.Range(f"A3:{LASTC}3")
            h.Interior.Color = NAVY
            h.Font.Color = 0xFFFFFF
            h.Font.Bold = True
            ws.Range(f"B3:{LASTC}3").HorizontalAlignment = -4152
            # values
            n = len(grid)
            data = tuple(tuple("" if c is None else c for c in line) for line in grid)
            rng = ws.Range(ws.Cells(5, 1), ws.Cells(4 + n, N + 1))
            rng.Formula = data
            # formats
            for row in self.rows:
                rr = row.r
                rowrng = ws.Range(ws.Cells(rr, 1), ws.Cells(rr, N + 1))
                num = ws.Range(ws.Cells(rr, 2), ws.Cells(rr, N + 1))
                if row.kind == "sec":
                    rowrng.Interior.Color = NAVY
                    rowrng.Font.Color = 0xFFFFFF
                    rowrng.Font.Bold = True
                elif row.kind == "sub":
                    rowrng.Font.Bold = True
                    rowrng.Interior.Color = SUBFILL
                elif row.kind == "note":
                    ws.Cells(rr, 1).Font.Italic = True
                    ws.Cells(rr, 1).Font.Color = GREY
                    ws.Cells(rr, 1).Font.Size = 9
                elif row.kind in ("inp", "calc"):
                    num.NumberFormat = FMT[row.fmt]
                    num.HorizontalAlignment = -4152
                    if row.indent:
                        ws.Cells(rr, 1).IndentLevel = row.indent
                    if row.kind == "inp":
                        num.Font.Color = BLUE
                        for ci in range(N):
                            if isinstance(row.vals[ci], str) and not row.vals[ci].startswith("="):
                                ws.Cells(rr, 2 + ci).Font.Color = 0
                    if row.bold or row.hl:
                        rowrng.Font.Bold = True
                    if row.hl:
                        rowrng.Interior.Color = KEYFILL
                        rowrng.Borders(8).LineStyle = 1
                        rowrng.Borders(8).Weight = 1
            if carry_note:
                ws.Cells(last + 2, 1).Value = "Analyst commentary (carried over from the earlier build)"
                ws.Cells(last + 2, 1).Font.Bold = True
                ws.Cells(last + 3, 1).Value = carry_note
                ws.Cells(last + 3, 1).Font.Italic = True
            ws.Activate()
            xl.ActiveWindow.FreezePanes = False
            ws.Range("B4").Select()
            xl.ActiveWindow.FreezePanes = True
            ws.Range("A1").Select()
            xl.ActiveWindow.DisplayGridlines = False
            wb.Save()
            # error scan
            errs = []
            xl.ScreenUpdating = True
            for row in self.rows:
                if row.kind == "calc":
                    for ci in range(N):
                        if row.vals[ci] is not None:
                            t = ws.Cells(row.r, 2 + ci).Text
                            if t.startswith("#"):
                                errs.append((row.key, QTRS[ci], t))
            return last, errs
        finally:
            wb.Close(False)
            xl.Quit()


def old_commentary(path, sheetname="Quarterly"):
    import openpyxl
    ws = openpyxl.load_workbook(path)[sheetname]
    best = None
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and len(v) > 200 and not v.startswith("Source") and not v.startswith("Interest-rate"):
            best = v
    return best


def old_vals(folder_key):
    """Existing (pre-rebuild) Quarterly values from the backup copy: label -> [Q1FY26..Q1FY27] (None where absent)."""
    import openpyxl, glob
    bk = os.path.join(os.path.dirname(os.path.abspath(__file__)), "backup")
    f = os.path.join(bk, folder_key.replace(" ", "_").replace("&", "_") + ".xlsx")
    ws = openpyxl.load_workbook(f, data_only=False)["Quarterly"]
    hdr = {}
    for c in range(2, ws.max_column + 1):
        v = ws.cell(3, c).value
        if v in QTRS:
            hdr[v] = c
    out = {}
    for r in range(4, ws.max_row + 1):
        lab = ws.cell(r, 1).value
        if not isinstance(lab, str) or len(lab) > 120:
            continue
        vals = [ws.cell(r, hdr[q]).value if q in hdr else None for q in QTRS]
        if any(v is not None for v in vals):
            out[lab] = vals
    return out


def show_old(folder_key):
    sys.stdout.reconfigure(encoding="utf-8")
    for k, v in old_vals(folder_key).items():
        print(k[:70].ljust(70), [None if x is None else (round(x, 4) if isinstance(x, float) else x) for x in v])
