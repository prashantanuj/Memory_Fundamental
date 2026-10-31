import win32com.client, os, sys, pythoncom
os.chdir("D:/AI Work/NBFCs Model")
ND = "n.d."
D = {
"Aadhar Housing": ({"Q1FY26": (.75, .75), "Q2FY26": (.75, .73), "Q3FY26": (.74, .74), "Q4FY26": (.73, .76), "Q1FY27": (.73, .78)},
 "Source: floating-rate stat line on the Q1FY26-Q1FY27 investor PPTs (% of Gross AUM / % of borrowings at floating rate; floating linked to RBI repo, T-bill/MIOIS, MCLR). Fixed = 1 - floating."),
"Aavas": ({"Q1FY26": (.70, "=69/88"), "Q2FY26": (.70, "=69/87"), "Q3FY26": (.70, "=69/87"), "Q4FY26": (.71, "=72/88"), "Q1FY27": (.71, "=73/87")},
 "Source: Robust Liability Management slide, Q1FY27 PPT (Jun-25 to Jun-26). AUM mix as disclosed. Borrowing mix re-based from the disclosed funding mix (fixed/floating/equity as % of AUM) by dropping the equity balancing figure: floating / (fixed + floating). Fixed = 1 - floating."),
"Aditya Birla": ({"Q1FY26": (.71, .61), "Q2FY26": (.70, .59), "Q3FY26": (.70, .56), "Q4FY26": (.70, .58), "Q1FY27": (.70, .56), "Q2FY27": (.70, .57)},
 "Source: Asset Liability Mix chart (Borrowings vs Advances) on the Well Matched ALM slide of each deck; Q4FY25 not available (deck not in folder). Company treats borrowings with contractual maturity under 1 year as floating, so the borrowing floating share is overstated vs a repricing view. Advances = overall lending portfolio."),
"Aptus": ({"Q1FY26": (.19, "=.36/.63"), "Q2FY26": (.18, "=.38/.64"), "Q3FY26": (.18, "=.39/.64"), "Q4FY26": (.18, "=.40/.63"), "Q1FY27": (None, None)},
 "Source: Fixed vs Floating (Assets vs Liabilities) slide, Q1FY26-Q4FY26 decks (82% of loan assets fixed at Mar-26, also stated in AR26). Borrowing mix re-based from the disclosed borrowing/equity split by excluding equity (e.g. Mar-26: floating 40% / (40%+23%)). The Q1FY27 deck dropped this slide - not disclosed."),
"Bajaj Finance": ({}, "Not disclosed as a % in the quarterly decks or AR26 (AR26 says only that the book carries fixed and floating assets/liabilities with differing maturity profiles)."),
"Bajaj Housing": ({}, "Not disclosed as a % in decks or AR26. Qualitative only: majority of advances are floating-rate (repo-linked home loans); borrowing mix being shifted towards floating (NHB refinance, floating-rate PTCs issued in FY26)."),
"Capri Global": ({}, "Not disclosed in decks or AR26."),
"Cholamandalam": ({}, "Not disclosed as a % in decks or AR26 (AR26: borrowing mix comprises both floating and fixed-rate instruments; no split given)."),
"CreditAccess": ({}, "Not disclosed in decks or AR26 (MFI loans are fixed-rate by nature; AR26 gives no borrowing split)."),
"Five-Star": ({"Q1FY26": (None, .69), "Q2FY26": (None, .65), "Q3FY26": (None, .67), "Q4FY26": (0, "=554205.67/(554205.67+265837.33)"), "Q1FY27": (None, None)},
 "Source: Q1-Q3FY26 decks, variable-rate borrowings of ~x% (Borrowing profile). Q4FY26 from AR26 Ind AS 107 note (Mar-26): all financial assets (loans) are fixed-rate; variable-rate liabilities Rs 5,542 Cr vs fixed Rs 2,658 Cr. Q4FY26/Q1FY27 decks do not repeat the figure."),
"IIFL": ({"Q4FY26": (None, "=10428.16/37414.1"), "FY26A": (None, "=10428.16/37414.1")},
 "Source: AR26 note 38C.1 (Mar-26): floating-rate borrowings Rs 10,428 Cr of total Rs 37,414 Cr (before swaps). AUM mix and other quarters not disclosed."),
"India Shelter": ({}, "Not disclosed as a % (AR26: most of the borrowings are at floating rate - qualitative only)."),
"Jio Financial": ({}, "Not disclosed as a % in decks or AR26."),
"L&T Finance": ({"Q4FY25": ("=26966.75/96189.93", "=20124.54/91154.57"), "Q4FY26": ("=31801.35/119917.27", "=31997.05/140192.85")},
 "Source: AR26 note Interest rate risk on assets and liabilities (standalone, Mar-25 and Mar-26): variable-rate loans Rs 31,801 Cr of Rs 1,19,917 Cr; variable-rate borrowings Rs 31,997 Cr of Rs 1,40,193 Cr (before swaps). Intra-year quarters not disclosed."),
"Mahindra": ({"Q1FY26": (None, .44), "Q2FY26": (None, .41), "Q3FY26": (None, .40), "Q4FY26": ("=4173.26/122842.73", .40), "Q1FY27": (None, .44), "FY26A": ("=4173.26/122842.73", .40)},
 "Source: borrowings - x% of the overall borrowing is at floating rate footnote in each deck (on FV/principal value). AUM - Q4FY26 only, from AR26 note: floating-rate loans Rs 4,173 Cr of gross carrying value Rs 1,22,843 Cr (book is overwhelmingly fixed-rate); other quarters not disclosed."),
"Manappuram": ({}, "Not disclosed in decks (only a legacy FY23 reference to fixed-rate USD notes); no AR26 in folder."),
"Muthoot": ({}, "Not disclosed as a % in decks or AR26 (AR26: floating-rate borrowing book; fixed rates held on bulk borrowings and longer-maturity advances - qualitative only)."),
"Northern Arc": ({"Q4FY25": (None, None), "Q4FY26": (None, None)}, ""),
"PNB Housing": ({"Q4FY26": (None, .70)}, "Source: AR26 - about 70% of the borrowing is in floating cost (Mar-26, approximate). Other quarters and AUM mix not disclosed."),
"Piramal": ({}, "Not disclosed as a % (AR26: policy to maintain a stable fixed-floating ratio; no split given)."),
"Shriram": ({}, "Not disclosed in decks or AR26."),
"Sundaram": ({"Q4FY26": ("=752.38/(55382.74+752.38)", "=8937.02/54641.97"), "FY26A": ("=752.38/(55382.74+752.38)", "=8937.02/54641.97")},
 "Source: AR26 note on interest-rate profile (Mar-26, standalone): floating-rate loans Rs 752 Cr vs fixed-rate loans Rs 55,383 Cr; floating-rate financial liabilities Rs 8,937 Cr of Rs 54,642 Cr (before swaps - some variable borrowings are swapped to fixed). Quarterly not disclosed."),
"Tata Capital": ({"Q4FY26": (None, .50)}, "Source: AR26 standalone note (Mar-26): variable-rate borrowings 50% / fixed 50% (Mar-25: 50/50). Consolidated Mar-26: 48% variable. AUM mix and intra-year quarters not disclosed."),
}
LAB = ["Floating rate - % of AUM", "Fixed rate - % of AUM", "Floating rate - % of borrowings", "Fixed rate - % of borrowings"]
NAC = {"Q4FY25": ("=1-647371.53/(647371.53+441348.95)", "=695862.18/(695862.18+282577.36)"),
       "Q4FY26": ("=1-817539.43/(817539.43+431737.4)", "=735442.71/(735442.71+484394.91)")}
NACNOTE = "Source: AR26 Ind AS 107 interest-rate profile (consolidated on-book loans and debt securities & borrowings, Mar-25 and Mar-26; loans tie to BS Loans Rs 12,493 Cr). AUM here = on-book loans only (off-book/assigned book not split). Intra-year quarters not disclosed."


def colL(c):
    r = ""
    while c:
        c, m = divmod(c - 1, 26)
        r = chr(65 + m) + r
    return r


def run(f):
    key = next(k for k in D if k in f)
    data, note = D[key]
    pythoncom.CoInitialize()
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    wb = xl.Workbooks.Open(os.path.abspath(f))
    try:
        ws = wb.Worksheets("Quarterly")
        maxc = ws.Cells(3, ws.Columns.Count).End(-4159).Column
        hdr = {str(ws.Cells(3, c).Value): c for c in range(2, maxc + 1) if ws.Cells(3, c).Value}
        last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
        txt = str(ws.Cells(last, 1).Value)
        if "Interest-rate mix" in str(ws.Cells(last, 1).Value) or any("Interest-rate mix" in str(ws.Cells(r, 1).Value) for r in range(1, last + 1)):
            wb.Close(False); xl.Quit(); return key, "ALREADY DONE"
        if key == "Northern Arc":
            R, insert = last + 2, False
        elif len(txt) > 150:
            R, insert = last, True
        else:
            R, insert = last + 2, False
        if insert:
            ws.Rows(f"{R}:{R+6}").Insert()
        tmpl = None
        for r in range(5, last):
            c = ws.Cells(r, 2)
            if c.Value is not None and "%" in str(c.NumberFormat):
                tmpl = r
                break
        if tmpl is None:
            tmpl = 6
        for i in range(1, 5):
            ws.Range(ws.Cells(tmpl, 1), ws.Cells(tmpl, maxc)).Copy()
            ws.Range(ws.Cells(R + i, 1), ws.Cells(R + i, maxc)).PasteSpecial(-4122)
            rng = ws.Range(ws.Cells(R + i, 2), ws.Cells(R + i, maxc))
            rng.NumberFormat = "0.0%"
            rng.HorizontalAlignment = -4152
        ws.Cells(R, 1).Value = "Interest-rate mix - floating vs fixed (% of AUM / % of borrowings)"
        ws.Cells(R, 1).Font.Bold = True
        for i, l in enumerate(LAB):
            ws.Cells(R + 1 + i, 1).Value = l
        q4 = hdr.get("Q4FY26")
        for h, c in hdr.items():
            if key == "Northern Arc":
                d = NAC.get(h)
            else:
                d = data.get(h)
                if d is None and h == "FY26A" and data.get("Q4FY26"):
                    d = data["Q4FY26"]
            for rowoff, pi in ((1, 0), (3, 1)):
                v = d[pi] if d else None
                if v is None:
                    for rr in (R + rowoff, R + rowoff + 1):
                        ws.Cells(rr, c).Value = ND
                        ws.Cells(rr, c).HorizontalAlignment = -4152
                else:
                    ws.Cells(R + rowoff, c).Formula = v
                    ws.Cells(R + rowoff + 1, c).Formula = "=1-" + colL(c) + str(R + rowoff)
        ws.Range(ws.Cells(4, 1), ws.Cells(4, 1)).Copy()
        ws.Cells(R + 5, 1).PasteSpecial(-4122)
        ws.Cells(R + 5, 1).Value = NACNOTE if key == "Northern Arc" else note
        xl.CutCopyMode = False
        wb.Save()
        res = (key, R, insert, sorted(hdr))
    finally:
        wb.Close(False)
        xl.Quit()
    return res


if __name__ == "__main__":
    for f in sys.argv[1:]:
        try:
            print(run(f))
        except Exception as e:
            print("ERR", f, e)
