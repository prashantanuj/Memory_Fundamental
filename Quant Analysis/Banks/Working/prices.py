"""Download monthly prices (Yahoo Finance chart API) for the 30 banks into prices.csv."""
import csv, datetime as dt, json, sys, time, urllib.request

TICKERS = {
 "ICICI Bank": "ICICIBANK", "HDFC Bank": "HDFCBANK", "Axis Bank": "AXISBANK",
 "Kotak Mahindra Bank": "KOTAKBANK", "Federal Bank": "FEDERALBNK", "Karur Vysya Bank": "KARURVYSYA",
 "City Union Bank": "CUB", "South Indian Bank": "SOUTHBANK", "Tamilnad Mercantile Bank": "TMB",
 "DCB Bank": "DCBBANK", "Karnataka Bank": "KTKBANK", "IndusInd Bank": "INDUSINDBK", "RBL Bank": "RBLBANK",
 "Yes Bank": "YESBANK", "Bandhan Bank": "BANDHANBNK", "AU Small Finance Bank": "AUBANK",
 "IDFC First Bank": "IDFCFIRSTB", "State Bank of India": "SBIN", "Bank of Baroda": "BANKBARODA",
 "Bank of India": "BANKINDIA", "Bank of Maharashtra": "MAHABANK", "Canara Bank": "CANBK",
 "Central Bank of India": "CENTRALBK", "Indian Bank": "INDIANB", "Punjab National Bank": "PNB",
 "Union Bank of India": "UNIONBANK", "Equitas Small Finance Bank": "EQUITASBNK",
 "Ujjivan Small Finance Bank": "UJJIVANSFB", "Jana Small Finance Bank": "JSFB",
 "Utkarsh Small Finance Bank": "UTKARSHBNK"}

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
