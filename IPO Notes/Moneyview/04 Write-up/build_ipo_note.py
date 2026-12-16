"""Build the Moneyview IPO note. Forecast tables are read from the model workbook."""
from _docx_helpers import *
from _ratio_tables import add_financials

# ---------------- header ----------------
t = doc.add_table(rows=1, cols=3)
for j, (txt, al) in enumerate((("IPO NOTE", 0), ("UNRATED", 1), ("16th December 2026", 2))):
    c = t.cell(0, j)
    shade(c, "E2EFDA" if j == 1 else "DCE6F1")
    c.paragraphs[0].alignment = al
    c.paragraphs[0].paragraph_format.space_after = Pt(0)
    run(c.paragraphs[0], txt, 9, True, NAVY)
widths(t, [WIDTH / 3] * 3)

p = para(justify=False, after=0)
p.paragraph_format.space_before = Pt(4)
run(p, "Moneyview Limited", 14, True, NAVY)
para("Digital personal-loan platform with an NBFC subsidiary | Price Band: Rs 32-34/share | Issue: 24th to 28th September 2026 (closed, listed)", 9, justify=False)
note("This note assesses the company as of the offer. The issue has closed: the shares listed on 1-Oct-2026, reportedly at Rs 55 "
     "against the offer price of Rs 34 (web sources, not verified with the exchanges).")

t = doc.add_table(rows=1, cols=2)
left, right = t.cell(0, 0), t.cell(0, 1)
shade(left, "DCE6F1")
widths(t, [2.6, 4.7])


def cell_line(c, lead, text, size=8, first=False, justify=False):
    p = c.paragraphs[0] if first else c.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    if justify:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if lead:
        run(p, lead, size, True, NAVY if first else None)
    run(p, text, size)


cell_line(left, "ISSUE DETAILS", "", 9, first=True)
for k, v in (
    ("Price band / offer price", "Rs 32-34 / Rs 34"),
    ("Face value", "Re 1"),
    ("Lot size", "441 shares (Rs 14,994 at cap)"),
    ("Issue period", "24 to 28-Sep-2026 (anchor 23-Sep)"),
    ("Listing", "1-Oct-2026"),
    ("Exchanges", "NSE (designated) and BSE"),
    ("Issue size", "Rs 1,092 cr"),
    ("Fresh issue", "Rs 750 cr"),
    ("Offer for sale", "10.05 cr shares (Rs 342 cr)"),
    ("Post-issue shares", "176.02 cr (fully diluted)"),
    ("Post-issue market cap", "Rs 5,985 cr"),
    ("Book running lead managers", "Axis Capital, BofA Securities, IIFL Capital, Kotak Mahindra Capital"),
    ("Registrar", "MUFG Intime India"),
    ("Credit rating (subsidiary)", "India Ratings A- (Positive)"),
):
    cell_line(left, k + ": ", v)

cell_line(right, "BUSINESS OVERVIEW", "", 9, first=True)
for text in (
    "Moneyview runs a digital financial services platform whose main product is the unsecured personal loan. It acts as a "
    "lending service provider (LSP): it finds, assesses, services and collects from borrowers for its lending partners.",
    "Loans are booked by 22 personal-loan partners, including its wholly owned subsidiary Whizdm Finance (WFPL), an RBI-registered "
    "middle-layer NBFC. Fees come from the partner book, interest from the own book. We therefore analyse Moneyview as an "
    "NBFC on consolidated figures.",
    "At 30-Jun-2026 managed assets under management (AUM) were Rs 22,520 cr, 25% on the own book and 75% with partners, with "
    "14.0 cr registered and 1.19 cr monetised users and no branches.",
    "FY26 profit after tax (PAT) was Rs 243 cr, or Rs 397 cr before exceptional items. Q1FY27 PAT was Rs 174 cr against Rs 67 "
    "cr a year earlier. CRAR of the lending subsidiary was 24.3%.",
):
    cell_line(right, "", text, 8.5, justify=True)
note("Source: RHP dated 20-Sep-2026, prospectus dated 28-Sep-2026 and our estimates.")

# ---------------- ownership and management ----------------
head("SHAREHOLDING PATTERN")
src = openpyxl.load_workbook(os.path.join(HERE, "..", "02 Data Collection", "Moneyview - IPO Data Collection.xlsx"), data_only=True)["Shareholding"]
HOLD = []
for r in src.iter_rows(min_row=5, max_col=4, values_only=True):
    if r[0] == "Total":
        break
    HOLD.append((r[0], r[1], r[3] or 0))
PRE = sum(h[1] for h in HOLD)
assert PRE == 1539643033 and sum(h[2] for h in HOLD) == 100494200
NEW, OFS = 220588235, 100494200
POST = PRE + NEW
rows = [["Shareholder", "Pre-Offer %", "Post-Offer % (at cap)"]]
rows += [[n + (" (selling)" if s else ""), f"{a / PRE * 100:.2f}", f"{(a - s) / POST * 100:.2f}"] for n, a, s in HOLD]
rows.append(["New public shareholders (fresh issue and offer for sale)", "-", f"{(NEW + OFS) / POST * 100:.2f}"])
table(rows, first=4.3)
note("Pre-offer fully diluted, as in the RHP. Post-offer is our computation at Rs 34. Promoters and promoter group held 23.96% "
     "before the offer; promoters alone held 19.55%, below the 20% minimum contribution, and the company used the alternate "
     "route under the SEBI ICDR rules. The \"all others\" seller is a promoter-group member.")

head("BOARD OF DIRECTORS AND KEY MANAGERIAL PERSONNEL")
table([
    ["Name", "Designation"],
    ["Puneet Agarwal", "Promoter; Managing Director and Chief Executive Officer"],
    ["Sanjay Aggarwal", "Promoter; Executive Director and Chief Technology Officer"],
    ["Subrata Mitra", "Non-Executive Director (nominee of Accel)"],
    ["Sameer Kumar Baisiwala; Alpana Parida; Anil Berera", "Independent Directors (appointed August-September 2025)"],
    ["Saurav Goyal", "Chief Financial Officer (from September 2025)"],
    ["Sushma Abburi", "Promoter; Chief Product Officer"],
    ["Rahul Patidar", "Chief Risk Officer, WFPL"],
    ["S V Prasanth Naidu", "Chief Marketing Officer"],
    ["Ankit Kumar Jain", "Company Secretary and Compliance Officer"],
], first=2.9, left=True)

# ---------------- industry ----------------
head("INDUSTRY OVERVIEW")
para("Per the industry report in the RHP, retail loan sanctions were about Rs 76.6 lakh crore in FY26 and are projected at Rs "
     "138-151 lakh crore by FY31 (13-15% CAGR). Unsecured loans were Rs 31.7 lakh crore, after about 44% CAGR over FY21-26, "
     "with 17-19% CAGR expected ahead.")
para("Personal loan sanctions grew from Rs 2.5 lakh crore in FY21 to Rs 14.8 lakh crore in FY26 and are projected at Rs 33-36 "
     "lakh crore by FY31. Digital lenders had about 15% of unsecured personal loans in FY26 and are expected to grow at 26-27% "
     "against 16-18% for others. The segment is competitive and closely watched by the RBI, and loss rates can move sharply.")

# ---------------- strengths ----------------
head("KEY STRENGTHS")
bullet("Scale and growth", "Managed AUM rose from Rs 12,885 cr in FY24 to Rs 21,380 cr in FY26 and was 27% higher year on year "
       "in June 2026. Disbursals grew 40% in Q1FY27.")
bullet("Capital-light partner model", "Three-quarters of AUM sits with partners, and fees and commission were 59% of Q1FY27 total "
       "income.")
bullet("User base and repeat business", "1.19 crore users have been monetised out of 14.0 crore registered. Repeat borrowers "
       "rose from 42% of AUM in FY24 to 63% in June 2026.")
bullet("Operating leverage", "Marketing cost to disbursals fell from 2.92% in FY24 to 1.71% in Q1FY27, and cost to net total "
       "income from 64% to 44%.")
bullet("Broad funding", "48 financial partners and 50 debt partners, including 17 banks. Partner concentration is falling: the "
       "top ten gave 39% of revenue in Q1FY27 against 57% in FY24.")
bullet("Capital", "WFPL CRAR of 24.3% against a 15% minimum, and a rating upgrade to A- in August 2025.")

# ---------------- business mix ----------------
head("BUSINESS MIX AND OPERATIONS")
table([
    ["Metric", "FY24", "FY25", "FY26", "Jun-25 / Q1FY26", "Jun-26 / Q1FY27"],
    ["Managed AUM (Rs cr)", "12,885", "16,715", "21,380", "17,708", "22,520"],
    ["  Own book (WFPL)", "2,037", "3,933", "5,571", "4,550", "5,657"],
    ["  Partner lenders", "10,847", "12,782", "15,809", "13,158", "16,863"],
    ["Disbursals (Rs cr)", "14,527", "17,621", "23,099", "5,099", "7,152"],
    ["Repeat borrowers' share of AUM", "42.1%", "52.9%", "60.9%", "-", "62.7%"],
    ["Registered users (cr)", "8.33", "10.96", "13.41", "11.44", "14.03"],
    ["Monetised users (cr)", "0.46", "0.75", "1.08", "0.81", "1.19"],
    ["Personal loan partners", "18", "18", "22", "18", "22"],
    ["Loan margin (on disbursals)", "7.48%", "8.21%", "8.55%", "8.58%", "8.96%"],
    ["Marketing cost / disbursals", "2.92%", "2.42%", "1.90%", "2.11%", "1.71%"],
    ["Employees", "471", "667", "725", "669", "798"],
], first=2.5)
para("Longer-tenure loans (about Rs 96,000 over 23 months) were 72% of AUM in June 2026; the small-ticket product averages Rs "
     "20,000 over 8 months. South India is 37% of managed AUM, north 21% and east 19%.")

# ---------------- financials ----------------
head("FINANCIAL PERFORMANCE")
table([
    ["Metric (Rs cr)", "FY24", "FY25", "FY26", "Q1FY26", "Q1FY27"],
    ["Fees and commission", "1,015", "1,487", "1,899", "392", "633"],
    ["Interest on own-book loans", "301", "789", "1,313", "283", "387"],
    ["Total income", "1,389", "2,379", "3,404", "703", "1,065"],
    ["Finance costs", "126", "370", "632", "134", "188"],
    ["Operating expense", "813", "1,022", "1,255", "279", "383"],
    ["Impairment (own book and guarantees)", "253", "668", "984", "200", "261"],
    ["Exceptional items", "-", "-", "207", "-", "-"],
    ["Profit after tax", "171", "240", "243", "67", "174"],
    ["PAT before exceptional items", "171", "240", "397", "67", "174"],
    ["Return on equity, before exceptional", "-", "13.63%", "19.18%", "13.74%*", "29.93%*"],
    ["Diluted EPS (Rs)", "1.19", "1.58", "1.57", "0.43", "1.12"],
], first=2.5)
note("From the RHP. *Annualised. Quarterly EPS is not annualised.")
para("Total income grew 71% in FY25 and 43% in FY26, and profit before exceptional items grew 65% in FY26. Reported profit was "
     "flat in FY26 because of two exceptional items: a one-time incentive of Rs 160 cr to the Managing Director and CEO, and a "
     "net cyber fraud loss of Rs 47 cr at WFPL.")
para("The Q1FY27 step-up (PAT up 159%) came mainly from 62% higher fee income, while operating expense rose 37% and impairment 30%. One quarter is too "
     "short a record to treat that run rate as settled, although our FY27E needs only a similar quarterly profit for the rest "
     "of the year. Operating cash flow was negative in FY24-26, as loan growth absorbed cash, and positive Rs 117 cr in Q1FY27.")

head("ASSET QUALITY, FUNDING AND CAPITAL")
table([
    ["Metric", "FY24", "FY25", "FY26", "Jun-25", "Jun-26"],
    ["Gross Stage 3 (own book)", "0.94%", "1.88%", "2.74%", "2.58%", "2.72%"],
    ["Net Stage 3", "0.18%", "0.47%", "0.65%", "0.65%", "0.59%"],
    ["Stage 3 provision coverage", "80.49%", "75.50%", "76.65%", "75.50%", "78.93%"],
    ["Stage 2 share", "2.57%", "2.96%", "2.72%", "2.88%", "3.27%"],
    ["Loans written off, net (Rs cr)#", "74", "260", "430", "68", "146"],
    ["Default loss guarantee expense (Rs cr)#", "131", "322", "451", "82", "101"],
    ["Platform-wide annualised losses", "7.93%", "7.07%", "6.95%", "6.97%", "6.90%"],
    ["Bounce rate (month)", "7.92%", "7.43%", "6.37%", "7.53%", "6.36%"],
    ["Total borrowings (Rs cr)", "1,709", "3,413", "5,157", "4,070", "5,485"],
    ["Debt / equity (x)", "1.06", "1.78", "2.32", "2.04", "2.27"],
    ["CRAR (WFPL)", "26.66%", "24.32%", "24.00%", "23.42%", "24.32%"],
], first=2.6)
note("#Quarter figures are not annualised.")
para("The headline ratios understate the loss rate. On our computation, write-offs and the change in provisions were about "
     "11% of average own-book loans in FY26 and Q1FY27; loans are written off early, so the Stage 3 stock stays low. Portfolio "
     "yield of about 28% pays for this. Losses on partner loans show up separately as default loss guarantee (DLG) expense.")
para("DLG outstanding was Rs 1,061 cr at June 2026, or 43.9% of net worth, up from 28.4% in FY24. Of the fresh issue, Rs 325 cr "
     "is earmarked for DLG support over FY27-28.")
para("At June 2026 debentures were 63% of borrowings, bank term loans 15%, securitisation 12%, financial institution loans 8% "
     "and commercial paper 4%. The cost of borrowing was 14.14% annualised (FY26: 14.74%), high for an A- lender. The company "
     "guarantees WFPL borrowings of Rs 4,464 cr. WFPL's liquidity coverage ratio was 174%.")

# ---------------- risks ----------------
head("KEY RISKS")
bullet("Unsecured lending", "All portfolio loans are unsecured. On our model, 50 bp more own-book credit cost lowers FY28E "
       "profit by about 4%, and 25 bp more guarantee cost by about 5%.")
bullet("Guarantee exposure", "Losses on partner loans fall on Moneyview through DLG cover, and the exposure has grown faster than "
       "net worth.")
bullet("Partner dependence", "Most AUM and fee income depend on partners continuing to lend and on the fee terms. On our model, a "
       "10% lower fee rate cuts FY27E profit by about 28%.")
bullet("Regulation", "Digital lending, DLG and unsecured credit rules are still changing.")
bullet("SEBI settlement application", "One WFPL debenture issue, down-sold to 254 holders, crossed the 200-holder private "
       "placement limit. The debentures were redeemed in June 2025; WFPL filed for settlement on 19-Feb-2026 and it was "
       "pending at the RHP date.")
bullet("Technology and fraud", "In August 2025 attackers exploited interfaces with banking partners and debited WFPL's account; "
       "Rs 48 cr was involved, with part recovered.")
bullet("Audit remarks", "Auditors reported modifications for FY24-26 on accounting-software back-up and audit trail, and the "
       "fraud instance in FY26. The company says these are remediated except one third-party application.")
bullet("Complaints and governance", "After the draft filing, complaints were made to SEBI and the lead managers, mostly by "
       "borrowers on collection practices and RBI norms; the company denies the allegations. The one-time CEO incentive equalled "
       "40% of FY26 profit before exceptional items.")
bullet("Litigation", "No outstanding case against the company or its subsidiaries is disclosed. A director, Subrata Mitra, has a "
       "pending FEMA show-cause matter arising from a nominee directorship in another company.")

# ---------------- offer and valuation ----------------
head("IPO STRUCTURE AND USE OF PROCEEDS")
para("The offer had a fresh issue of Rs 750 cr and an offer for sale of 10.05 cr shares (Rs 342 cr) by the two founders, a "
     "promoter-group member and investors including Accel, Tiger Global's Internet Fund III and Ribbit. Of the fresh money, Rs "
     "325 cr supports default loss guarantees (Rs 125 cr in FY27, Rs 200 cr in FY28), Rs 250 cr is capital for WFPL in FY27 and "
     "the rest is for general corporate purposes. Offer expenses were Rs 91 cr, shared pro rata with the sellers.")

head("VALUATION")
table([
    ["At offer price of Rs 34", "Pre-issue", "Post-issue"],
    ["Shares, fully diluted (cr)", "153.96", "176.02"],
    ["Market capitalisation (Rs cr)", "5,235", "5,985"],
    ["Net worth, Jun-26 (Rs cr)", "2,415", "3,103"],
    ["Book value per share (Rs)", "15.73", "17.63"],
    ["P/BV on Jun-26 book (x)", "2.16", "1.93"],
    ["P/ABV on Jun-26 book (x)", "2.19", "1.95"],
    ["P/E on FY26 reported earnings (x)", "21.6", "24.7"],
    ["P/E on FY26 earnings before exceptional items (x)", "13.2", "15.1"],
], first=3.1)
note("Post-issue net worth adds the fresh issue net of the company's share of expenses. Adjusted book deducts net Stage 3 loans.")

pat, bv, abv = row("PL", "Profit After Tax (PAT = PBT - Tax)"), row("Ratios", "Book Value per Share (Rs)"), \
    row("Ratios", "Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares")
roa, roe = row("Ratios", "ROAA"), row("Ratios", "ROAE (%) = ROAA x Leverage")
aum = [v / 10 for v in row("Ratios", "Memo: Managed AUM")]
assert abs(row("PL", "Profit After Tax (PAT = PBT - Tax)")[3] - 692.3) < 0.1
table([
    ["Our estimates (Rs cr)", "FY26A", "FY27E", "FY28E", "FY29E"],
    ["Managed AUM"] + [fmt(v, "n") for v in aum[2:]],
    ["Profit after tax"] + [fmt(v, "n") for v in pat[2:]],
    ["RoA"] + [fmt(v, "p") for v in roa[2:]],
    ["RoE"] + [fmt(v, "p") for v in roe[2:]],
    ["P/BV at Rs 34 (x)"] + [fmt(34 / v, "d") for v in bv[2:]],
    ["P/ABV at Rs 34 (x)"] + [fmt(34 / v, "d") for v in abv[2:]],
    ["P/E at Rs 34, post-issue shares (x)"] + [fmt(MCAP / v, "d") for v in pat[2:]],
], first=3.1)
note("FY26A P/BV and P/ABV are on the FY26 book before the fresh issue.")

head("PEER COMPARISON")
table([
    ["Company", "AUM Mar-26 (Rs cr)", "PAT FY26 (Rs cr)", "RoNW FY26", "P/BV (x)", "P/E (x)"],
    ["Moneyview (at Rs 34)", "21,380", "243", "17.85%", "2.33", "21.7"],
    ["OnEMI Technology", "7,066", "281", "20.96%", "3.15", "16.6"],
    ["PB Fintech", "-", "670", "9.17%", "11.01", "120.3"],
    ["One97 Communications", "-", "552", "4.61%", "7.29", "213.5"],
    ["Bajaj Finance", "5,09,975", "19,332", "17.19%", "5.61", "33.7"],
    ["SBI Cards", "56,926", "2,167", "13.72%", "3.84", "28.0"],
], first=2.1)
note("As disclosed in the RHP; peer prices of 18-Sep-2026. P/BV is our computation on FY26 net asset value per share (pre-offer "
     "for Moneyview, whose RoNW is before exceptional items). Business models differ widely.")

head("VALUATION AND RATING: UNRATED")
para(f"At Rs 34 Moneyview was offered at 1.93x post-issue June 2026 book and {34 / abv[3]:.2f}x FY27E adjusted book on our "
     f"estimates, falling to {34 / abv[4]:.2f}x on FY28E. This is below all five listed peers in the RHP on book value. The "
     "closest in business, OnEMI, traded at 3.15x its FY26 book against 2.33x for Moneyview on the same basis.")
para(f"We estimate PAT rising to Rs {pat[3]:,.0f} cr in FY27E and Rs {pat[5]:,.0f} cr in FY29E, with RoE of {roe[3] * 100:.1f}% "
     f"and {roe[5] * 100:.1f}%. At the offer price the valuation was modest for that return profile, and it left room for the "
     "risks: unsecured lending, guarantee exposure and partner dependence.")
para(f"The reported listing price of Rs 55 changes the picture. It is about {55 / abv[3]:.2f}x FY27E and {55 / abv[4]:.2f}x "
     "FY28E adjusted book, which asks for our estimates to be delivered with little slippage. We do not assign a rating or a "
     "target price; the listing price should be confirmed before any view on the current valuation.")

head("KEY MONITORABLES")
for lead, text in (
    ("Credit and guarantee cost", "own-book write-offs, DLG expense and DLG outstanding against net worth."),
    ("Fee rate", "fees to average managed AUM and partner additions or exits."),
    ("Run rate", "whether the Q1FY27 profit holds through FY27."),
    ("Regulation and SEBI", "changes to DLG or digital lending rules; the outcome of the settlement application."),
    ("Funding", "borrowing cost, rating action and CRAR after the infusion."),
):
    bullet(lead, text)

# ---------------- financials ----------------
head("FINANCIALS")
add_financials()

head("DISCLAIMER")
para("This note on Moneyview Limited is prepared for internal research use from the Red Herring Prospectus dated September 20, "
     "2026, the Prospectus dated September 28, 2026 and our estimates. It is written after the close of the offer; the listing "
     "price is from web sources and has not been verified. It is not investment advice and does not constitute an offer or "
     "solicitation to buy or sell any security. Forecasts rest on our assumptions, as the company gives no guidance, and actual "
     "results may differ materially. Peer and industry figures are as disclosed in the RHP and have not been independently "
     "verified. Investors should read the full offer documents, including the Risk Factors section, before making an investment "
     "decision.", 8)

doc.save(OUT)
print(OUT)
