"""Download monthly prices (Yahoo Finance chart API) for the 31 NBFCs into prices.csv."""
import csv, datetime as dt, json, sys, time, urllib.request

TICKERS = {'Aditya Birla Capital': 'ABCAPITAL', 'Bajaj Finance': 'BAJFINANCE', 'Capri Global Capital': 'CGCL', 'Cholamandalam Inv & Fin': 'CHOLAFIN', 'HDB Financial Services': 'HDBFS', 'IIFL Finance': 'IIFL', 'L&T Finance': 'LTF', 'Northern Arc Capital': 'NORTHARC', 'Piramal Finance': 'PIRAMALFIN', 'Poonawalla Fincorp': 'POONAWALLA', 'Tata Capital': 'TATACAP', 'Manappuram Finance': 'MANAPPURAM', 'Muthoot Finance': 'MUTHOOTFIN', 'Aadhar Housing Fin': 'AADHARHFC', 'Aavas Financiers': 'AAVAS', 'Aptus Value Housing': 'APTUS', 'Bajaj Housing Finance': 'BAJAJHFL', 'Can Fin Homes': 'CANFINHOME', 'Home First Finance': 'HOMEFIRST', 'India Shelter Finance': 'INDIASHLTR', 'LIC Housing Finance': 'LICHSGFIN', 'PNB Housing Finance': 'PNBHOUSING', 'Repco Home Finance': 'REPCOHOME', 'Sammaan Capital': 'SAMMAANCAP', 'Five-Star Business Fin': 'FIVESTAR', 'M & M Financial Services': 'M%26MFIN', 'Shriram Finance': 'SHRIRAMFIN', 'Sundaram Finance': 'SUNDARMFIN', 'CreditAccess Grameen': 'CREDITACC', 'Satin Creditcare': 'SATIN', 'SBI Card': 'SBICARD'}

out = sys.argv[1]
rows = []
for bank, t in TICKERS.items():
    url = (f"https://query1.finance.yahoo.com/v8/finance/chart/{t}.NS"
           "?range=3y&interval=1d&events=div%2Csplits")
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    res = json.load(urllib.request.urlopen(req, timeout=60))["chart"]["result"][0]
    q = res["indicators"]["quote"][0]["close"]
    a = res["indicators"]["adjclose"][0]["adjclose"]
    for ts, c, ac in zip(res["timestamp"], q, a):
        if c and ac:
            d = dt.datetime.fromtimestamp(ts, dt.timezone.utc).date()
            rows.append((bank, d.isoformat(), round(c, 4), round(ac, 4)))
    for s in res.get("events", {}).get("splits", {}).values():
        print("split", bank, dt.date.fromtimestamp(s["date"]), s["splitRatio"])
    time.sleep(1)
with open(out, "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["bank", "date", "close", "adjclose"])
    w.writerows(rows)
print(len(rows), "rows")
