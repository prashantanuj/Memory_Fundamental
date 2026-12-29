from _docx_helpers import *


def add_financials():
    pat = row("PL", "Profit After Tax (PAT = PBT - Tax)")
    SHORT = {
        "Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares": "Adjusted BVPS (Rs)",
        "Yield on Advances (% , loan interest / average net advances)": "Yield on advances",
        "Cost of Funds (%, finance cost / average borrowings)": "Cost of funds",
        "Spread (%) = Yield on Advances - Cost of Funds": "Spread",
        "NIM (%) = NII / average Interest Earning Assets": "NIM (on interest earning assets)",
        "ROAA (%) = PAT / average Total Assets": "RoAA",
        "ROAE (%) = PAT / average Net Worth": "RoAE",
        "ROAE (%) = ROAA x Leverage": "RoAE",
    }


    def ratio_blocks():
        """Every block of the model's Ratios tab, in order."""
        ws = wb["Ratios"]
        blocks = []
        for r in range(4, ws.max_row + 1):
            label = ws.cell(r, 1).value
            if label is None:
                continue
            if ws.cell(r, 1).fill.fgColor.rgb.endswith("DDEBF7"):  # section bar
                blocks.append((label, [[label] + YEARS]))
                continue
            cells = [ws.cell(r, j) for j in range(2, 8)]
            if all(c.value is None for c in cells) or label.startswith("Market cap"):
                continue
            if label == "P/E (x)":
                blocks[-1][1].append(["P/E on post-issue mcap (x)"] + [fmt(MCAP / v, "d") for v in pat])
                continue
            out = []
            for c in cells:
                f = c.number_format
                kind = "p" if "%" in f else "x" if '"x"' in f else "d" if f == "#,##0.00" else "n"
                big = "Growth" in blocks[-1][0] and isinstance(c.value, (int, float)) and abs(c.value) > 4
                out.append(c.value if isinstance(c.value, str) else "n/m" if big else fmt(c.value, kind))
            blocks[-1][1].append([SHORT.get(label, label)] + out)
        return blocks


    for title, rows in ratio_blocks():
        rows[0][0] = "Rs Mn" if "(Rs Mn)" in title else "Metric"
        table(rows, first=2.5, size=8, title=title)
    note("FY26E-FY29E are our estimates. FY24A yield and NIM are shown as n/m: loans then ran for about three months and the "
         "opening book was very small. P/BV and P/ABV are at Rs 171 on each year's book; FY24A-26E are pre-issue.")

