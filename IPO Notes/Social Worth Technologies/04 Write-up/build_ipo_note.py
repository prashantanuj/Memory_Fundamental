"""Build the Social Worth Technologies (Fibe) IPO note. Forecast tables are read from the model workbook."""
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
run(p, "Social Worth Technologies Limited (Fibe)", 14, True, NAVY)
para("Digital consumer lender with an NBFC subsidiary | Price Band: Rs 170-179/share | Issue: 10th to 14th December 2026 (closed)", 9, justify=False)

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
    ("Price band", "Rs 170-179"),
    ("Face value", "Rs 5"),
    ("Lot size", "83 shares (Rs 14,857 at cap)"),
    ("Anchor allocation", "Rs 424 cr on 9-Dec"),
    ("Issue period", "10 to 14-Dec-2026"),
    ("Allotment / listing", "~15 and ~17-Dec-2026"),
    ("Exchanges", "BSE and NSE"),
    ("Issue size (at cap)", "Rs 1,418 cr"),
    ("Fresh issue", "Rs 750 cr"),
    ("Offer for sale", "3.73 cr shares (Rs 668 cr)"),
    ("Post-issue shares", "37.99-38.21 cr (fully diluted)"),
    ("Post-issue market cap", "Rs 6,496-6,800 cr"),
    ("Book running lead managers", "Kotak Mahindra Capital, Axis Capital, DAM Capital, JM Financial"),
    ("Registrar", "MUFG Intime India"),
    ("Credit rating (subsidiary)", "CRISIL A, CARE A (Stable)"),
):
    cell_line(left, k + ": ", v)

cell_line(right, "BUSINESS OVERVIEW", "", 9, first=True)
for text in (
    "Fibe (formerly EarlySalary) is a digital consumer finance platform focused on young, salaried, middle-income borrowers. "
    "It offers personal loans and purpose driven financing (checkout finance for education, insurance premium, healthcare, "
    "travel, rooftop solar and e-commerce).",
    "The listed company is the technology and holding company and has no borrowings of its own. Lending is done by its "
    "material subsidiary EarlySalary Services Private Limited, an RBI-registered NBFC, on its own book and through "
    "co-lending with 10 institutions. We therefore analyse Fibe as an NBFC on consolidated figures.",
    "As of 30-Sep-2026 assets under management (AUM) were Rs 10,854 cr (personal loans 76%, checkout finance 24%; 43% "
    "off the balance sheet), with 16.1 lakh active customers and 12,749 merchant touchpoints.",
    "FY26 PAT was Rs 257 cr (RoE 13.2%) and H1FY27 PAT was Rs 225 cr against Rs 126 cr a year earlier. CRAR of the lending "
    "subsidiary was 24.0%.",
):
    cell_line(right, "", text, 8.5, justify=True)
note("Source: RHP dated 4-Dec-2026 and our estimates. The price band advertisement was not obtained: price band, lot size, "
     "anchor allocation and dates are from press reports.")

# ---------------- ownership and management ----------------
head("SHAREHOLDING PATTERN")
HOLD = [("The Rise Fund III (TPG) (selling)", 78608800, 11713600), ("Norwest Capital (selling)", 45219200, 6738400),
        ("Eight Roads Ventures India III (selling)", 41949747, 6556000), ("Piramal Finance (selling)", 22833600, 3558400),
        ("Kariba Holdings V Mauritius II (selling)", 20000279, 250000), ("Social Worth Tech India LLP", 19921600, 0),
        ("International Finance Corporation", 17948800, 0), ("ESOP Management Trust", 16097600, 0),
        ("Chiratae Growth Fund I", 11303200, 0), ("IDG Ventures India Fund III (selling)", 9111967, 2496800),
        ("Other shareholders (including four smaller sellers)", 55017115, 6027200)]
PRE = sum(h[1] for h in HOLD)
NEW = 7500e6 / 179  # Rs 7,500 million fresh issue at Rs 179, in shares
assert PRE == 338011908 and sum(h[2] for h in HOLD) == 37340400
POST = PRE + NEW
rows = [["Shareholder", "Pre-Offer %", "Post-Offer % (at cap)"]]
rows += [[n, f"{a / PRE * 100:.2f}", f"{(a - s) / POST * 100:.2f}"] for n, a, s in HOLD]
rows.append(["New public shareholders (fresh issue and offer for sale)", "-", f"{(NEW + 37340400) / POST * 100:.2f}"])
table(rows, first=4.3)
note("Pre-offer fully diluted, as in the RHP. Post-offer is our estimate at Rs 179, assuming full subscription. There is no "
     "identifiable promoter; the founders are not selling.")

head("BOARD OF DIRECTORS AND KEY MANAGERIAL PERSONNEL")
table([
    ["Name", "Designation"],
    ["Akshay Mehrotra", "Co-founder; Managing Director and Group CEO (22 years; earlier Bajaj Allianz Life, Future Group)"],
    ["Ashish Sohan Goyal", "Co-founder; Chairperson, Executive Director and Group CFO (chartered accountant; earlier Bajaj Allianz General)"],
    ["Hemant Kaul", "Non-Executive Director (earlier Axis Bank, Bajaj Allianz General)"],
    ["Simit Batra", "Nominee Director of The Rise Fund; partner, TPG Capital India"],
    ["Subhasri Sriram", "Independent Director; MD and CEO, Shriram Capital"],
    ["Aseem Dhru", "Independent Director; Executive Vice-Chairman, SBFC Finance (earlier HDFC Bank)"],
    ["Hemant Kamala Jalan", "Independent Director; Managing Director, Indigo Paints"],
    ["Raj Dutta", "Independent Director; finance and corporate affairs"],
    ["Vimal Saboo", "CEO of the lending subsidiary (from July 2025)"],
    ["Anil Kumar Sinha; Balakrishnan Narayanan", "Chief Technology Officer; Chief Product and Analytics Officer"],
    ["Chetan Agarwal", "Company Secretary and Compliance Officer"],
], first=2.3, left=True)

# ---------------- industry ----------------
head("INDUSTRY OVERVIEW")
para("Per the industry report in the RHP, retail loan disbursements rose from Rs 31.5 lakh crore in FY20 to Rs 60.7 lakh crore "
     "in FY26. Personal loan disbursements grew from Rs 3.8 lakh crore to Rs 11.4 lakh crore (20.1% CAGR) and are projected "
     "at Rs 22.9-24.9 lakh crore by FY31. NBFC personal loan AUM grew at 18.3% over FY20-26, against 14.8% for banks.")
para("Checkout finance is the faster niche: the report projects healthcare to grow from about Rs 56,500 cr in FY26 to Rs "
     "1.33-1.45 lakh crore by FY31, and higher education from about Rs 41,100 cr to Rs 1.05-1.16 lakh crore. It places Fibe "
     "among the top five digital consumer lenders by AUM. The segment is unsecured, competitive and closely watched by the "
     "RBI, and credit cost has moved sharply with the cycle.")

# ---------------- strengths ----------------
head("KEY STRENGTHS")
bullet("Fast growth at scale", "AUM rose from Rs 4,064 cr in FY24 to Rs 8,603 cr in FY26 and was 69% higher year on year in "
       "September 2026.")
bullet("Two engines", "Checkout finance grew from 14% to 24% of AUM. It gave 55% of new customers in H1FY27 at no acquisition "
       "cost and has a lower early delinquency: 0.66% at nine months for FY26 loans against 2.10% for personal loans.")
bullet("Capital-light co-lending", "Partners fund 80-90% of each co-lent loan, and fees and guarantee premium were 35% of "
       "H1FY27 total income.")
bullet("Improving borrower quality", "Customers with a credit score of 731 and above rose from 76% in FY24 to 86% in FY26 "
       "(industry report), and 90% of customers score 700 or more.")
bullet("Funding and capital", "Cost of borrowing fell from 12.39% in FY24 to 10.63% in FY26 as ratings moved up to A. "
       "Borrowings are spread across term loans, debentures and securitisation; CRAR was 24.0%.")
bullet("Technology-led model", "95% of loans were processed by automated decisioning in H1FY27, and operating cost to average "
       "AUM fell from 8.69% in FY24 to 7.21% in FY26.")

# ---------------- business model ----------------
head("BUSINESS MIX AND OPERATIONS")
table([
    ["Metric", "FY24", "FY25", "FY26", "Sep-25 / H1FY26", "Sep-26 / H1FY27"],
    ["AUM (Rs cr)", "4,064", "5,268", "8,603", "6,435", "10,854"],
    ["  Personal loans", "3,483", "4,194", "6,657", "5,093", "8,255"],
    ["  Checkout finance", "581", "1,074", "1,946", "1,342", "2,598"],
    ["  On the balance sheet", "2,287", "3,214", "5,241", "3,936", "6,230"],
    ["  Co-lent (off balance sheet)", "1,777", "2,054", "3,362", "2,499", "4,624"],
    ["Disbursements (Rs cr)", "9,493", "11,375", "15,738", "6,906", "10,723"],
    ["AUM from existing customers", "55.8%", "53.5%", "45.3%", "49.6%", "45.2%"],
    ["Active customers (lakh)", "7.56", "9.06", "12.67", "10.07", "16.08"],
    ["Merchant touchpoints", "3,294", "6,571", "10,387", "8,361", "12,749"],
    ["Average ticket size (Rs)", "52,973", "66,275", "77,987", "76,339", "77,229"],
    ["Employees", "816", "862", "1,149", "1,013", "1,362"],
], first=2.5)
para("The average borrower is 32 years old with a monthly income of about Rs 38,000. A personal loan averaged Rs 93,700 over "
     "about 17 months in H1FY27, and a checkout loan Rs 49,100 over about 13 months. New customers still took 39% of personal "
     "loan disbursements, which carries more risk than repeat lending.")

# ---------------- financials ----------------
head("FINANCIAL PERFORMANCE")
table([
    ["Metric (Rs cr)", "FY24", "FY25", "FY26", "H1FY26", "H1FY27"],
    ["Interest on loans", "472", "767", "1,023", "440", "696"],
    ["Net interest income", "348", "574", "735", "318", "480"],
    ["Fees and guarantee premium", "284", "417", "540", "247", "391"],
    ["Operating expense", "268", "408", "507", "218", "341"],
    ["Impairment", "252", "466", "420", "201", "258"],
    ["Profit after tax", "101", "114", "257", "126", "225"],
    ["Operating cost / average AUM", "8.69%", "8.61%", "7.21%", "7.36%*", "6.92%*"],
    ["Cost of borrowing", "12.39%", "11.71%", "10.63%", "10.80%*", "11.10%*"],
    ["Return on average AUM", "3.36%", "2.44%", "4.19%", "4.30%*", "4.62%*"],
    ["Return on equity", "10.28%", "8.29%", "13.23%", "14.22%*", "19.08%*"],
    ["Diluted EPS (Rs)", "3.65", "3.67", "8.05", "3.98", "6.85"],
    ["Net asset value per share (Rs)", "-", "-", "68.00", "-", "78.45"],
], first=2.3)
note("From the RHP. *Half-year ratios annualised by us by doubling the RHP figure. FY26 return on AUM is before the exceptional "
     "item; RoE is after it (14.95% before). EPS is not annualised.")
para("Profit rose 126% in FY26 and 78% in H1FY27. Growth in the book drove income, operating cost rose more slowly than AUM, "
     "and impairment fell from 10.0% of average AUM in FY25 to 6.1% in FY26 and about 5.3% annualised in H1FY27. The fall in "
     "credit cost explains much of the step-up in returns, and it has not yet been tested at the present size of the book.")
para("FY26 carries an exceptional charge of Rs 33 cr, being perquisite tax paid by the company for its founders on their ESOP "
     "exercise. A large part of income depends on new disbursement and co-lending volume (processing and servicing fees, "
     "guarantee premium), which would slow quickly if lending were tightened.")

head("ASSET QUALITY, FUNDING AND CAPITAL")
table([
    ["Metric", "FY24", "FY25", "FY26", "Sep-25", "Sep-26"],
    ["Gross Stage 3", "1.95%", "2.90%", "1.20%", "1.79%", "1.56%"],
    ["Net Stage 3", "0.62%", "0.92%", "0.26%", "0.48%", "0.34%"],
    ["Stage 3 provision coverage", "68.63%", "68.98%", "78.59%", "73.46%", "78.29%"],
    ["Stage 2 share", "2.63%", "1.90%", "1.23%", "1.03%", "1.62%"],
    ["On-book write-offs, net (Rs cr)", "139", "233", "203", "127", "97"],
    ["Guarantee losses settled (Rs cr)", "41", "206", "135", "83", "80"],
    ["  as % of co-lent AUM#", "2.32%", "10.03%", "4.02%", "3.34%", "1.74%"],
    ["Collection efficiency", "98.74%", "98.96%", "99.50%", "99.43%", "99.42%"],
    ["Total borrowings (Rs cr)", "1,434", "1,873", "3,553", "2,619", "4,258"],
    ["Debt / equity (x)", "1.38", "1.10", "1.63", "1.43", "1.69"],
    ["CRAR (lending subsidiary)", "27.22%", "26.05%", "23.83%", "24.12%", "24.00%"],
], first=2.6)
note("#Half-year figures are not annualised.")
para("Headline asset quality needs to be read with three points. Loans over 180 days past due are written off and left out of "
     "AUM; the book is turning over quickly and growing fast, which lowers the ratios; and losses on co-lent loans appear "
     "not in Stage 3 but as default loss guarantee payments, which were Rs 206 cr in FY25. Guarantee cover is capped at 5% "
     "of co-lent loans.")
para("At September 2026 debentures were 45% of borrowings, bank term loans 25%, institution term loans 18% and securitisation "
     "11%. Coupons run from 6.5% to 13%. We assume gross Stage 3 of 1.65-1.75% and credit cost of about 5.4-5.5% of average "
     "AUM over FY27E-29E.")

# ---------------- risks ----------------
head("KEY RISKS")
bullet("Unsecured lending", "98.7% of AUM and 97.8% of on-book loans are unsecured. On our model, 50 bp more credit cost "
       "lowers FY28E profit by about 9%, so a return to FY25 loss levels would cut it sharply.")
bullet("Dependence on the subsidiary", "Lending, the NBFC registration and the funding sit in the subsidiary; the listed company "
       "guarantees its borrowings (Rs 3,745 cr).")
bullet("Co-lending and guarantees", "Partners can reduce volumes or change terms, and guarantee losses fall on Fibe.")
bullet("Regulation", "Digital lending, default loss guarantee and unsecured credit rules are still changing. The RBI levied a "
       "penalty of Rs 3.2 lakh on the subsidiary.")
bullet("New and repeat customers", "New borrowers take over a third of personal loan disbursements, while repeat borrowing by "
       "existing customers is a large source of business.")
bullet("Sourcing and technology", "Reliance on digital channels, affiliates, merchants, cloud providers and scoring models.")
bullet("Audit remarks", "Auditors reported modifications for FY24-26 on daily back-up and audit trail features of accounting "
       "software.")
bullet("Disclosure consistency", "The RHP shows different numbers in places (lender count; cross-sell AUM; the subsidiary's "
       "total capital against its stated CRAR).")
bullet("Litigation", "The subsidiary is complainant in 1,247 criminal cases; tax matters of Rs 15 cr against the company and "
       "Rs 8 cr against the subsidiary are pending.")

# ---------------- offer and valuation ----------------
head("IPO STRUCTURE AND USE OF PROCEEDS")
para("The offer has a fresh issue of Rs 750 cr and an offer for sale of 3.73 cr shares (Rs 668 cr at the cap) by existing "
     "investors, led by The Rise Fund (1.17 cr shares), Norwest (0.67 cr) and Eight Roads (0.66 cr). Of the fresh money, Rs "
     "563 cr goes into the lending subsidiary as capital (Rs 400 cr in FY27 and Rs 163 cr in FY28) and the rest is for general "
     "corporate purposes. Up to Rs 4 cr is reserved for employees. Offer expenses are not disclosed; we assume Rs 30 cr to the "
     "company.")
para("Secondary transfers between September and November 2026 were made at Rs 230 a share, above the price band.")

head("VALUATION")
table([
    ["At cap price of Rs 179", "Pre-issue", "Post-issue"],
    ["Shares, fully diluted (cr)", "33.80", "37.99"],
    ["Market capitalisation (Rs cr)", "6,050", "6,800"],
    ["Net worth, Sep-26 (Rs cr)", "2,524", "3,274"],
    ["Book value per share (Rs)", "78.45", "86.18"],
    ["P/BV on Sep-26 book (x)", "2.28", "2.08"],
    ["P/ABV on Sep-26 book (x)", "2.30", "2.09"],
    ["P/E on FY26 earnings (x)", "23.5", "26.4"],
], first=3.1)
note("Post-issue net worth adds the Rs 750 cr fresh issue before issue costs. Pre-issue book value per share is the RHP figure, "
     "which leaves out ESOP trust shares. Adjusted book deducts net Stage 3 loans.")

pat, bv, abv = row("PL", "Profit After Tax (PAT = PBT - Tax)"), row("Ratios", "Book Value per Share (Rs)"), \
    row("Ratios", "Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares")
roa = row("Ratios", "ROAA")
roe = row("Ratios", "ROAE (%) = ROAA x Leverage")
aum = [v / 10 for v in row("Ratios", "Memo: AUM")]
table([
    ["Our estimates (Rs cr)", "FY26A", "FY27E", "FY28E", "FY29E"],
    ["AUM"] + [fmt(v, "n") for v in aum[2:]],
    ["Profit after tax"] + [fmt(v, "n") for v in pat[2:]],
    ["RoA"] + [fmt(v, "p") for v in roa[2:]],
    ["RoE"] + [fmt(v, "p") for v in roe[2:]],
    ["P/BV at Rs 179 (x)"] + [fmt(179 / v, "d") for v in bv[2:]],
    ["P/ABV at Rs 179 (x)"] + [fmt(179 / v, "d") for v in abv[2:]],
    ["P/E at Rs 179, post-issue shares (x)"] + [fmt(MCAP / v, "d") for v in pat[2:]],
], first=3.1)
note("FY26A P/BV and P/ABV are on the FY26 book before the fresh issue.")

head("PEER COMPARISON")
table([
    ["Company", "AUM Sep-26 (Rs cr)", "GNPA", "NNPA", "PCR", "RoA on AUM FY26", "RoE FY26", "P/BV (x)", "P/E (x)"],
    ["Fibe (at cap)", "10,854", "1.56%", "0.34%", "78.3%", "4.19%", "14.95%", "2.08", "26.4"],
    ["Bajaj Finance", "5,84,623", "1.06%", "0.42%", "60.0%", "4.17%", "18.35%", "5.48", "35.6"],
    ["SBI Cards", "58,376", "1.90%", "0.77%", "59.8%", "3.84%", "14.69%", "3.12", "24.7"],
    ["Poonawalla Fincorp", "74,008", "1.20%", "0.61%", "49.1%", "1.13%", "5.85%", "3.19", "73.2"],
    ["OnEMI Technology", "9,317", "2.18%", "0.34%", "84.6%", "5.05%", "23.97%", "2.46", "15.3"],
    ["Moneyview", "23,892", "2.42%", "-", "-", "-", "11.71%", "2.83", "34.3"],
], first=1.5, size=7.5)
note("Peers as disclosed in the RHP; prices of 3-Dec-2026 on September 2026 book; definitions differ by company. Fibe RoE is "
     "before the exceptional item.")

head("VALUATION AND RATING: UNRATED")
para(f"At the cap price Fibe is offered at 2.08x post-issue September 2026 book and {179 / abv[3]:.2f}x FY27E adjusted book on "
     f"our estimates, falling to {179 / abv[4]:.2f}x on FY28E. This is below all five listed peers in the RHP, whose P/BV "
     "ranges from 2.46x to 5.48x (average 3.42x). The closest business models, OnEMI and Moneyview, trade at 2.46x and 2.83x.")
para("A discount is reasonable given the smaller size, the A rating, the unsecured book and the reliance on co-lending with a "
     f"guarantee. Against it, growth is high and we estimate RoE rising from 13.2% in FY26 to {roe[3] * 100:.1f}% in FY27E "
     f"and {roe[5] * 100:.1f}% in FY29E. In our view the price is fair to modest for that growth, provided credit cost holds "
     "near 5.5% of AUM, well below the FY25 level. We do not assign a rating or a target price.")

head("KEY MONITORABLES")
for lead, text in (
    ("Credit cost", "early delinquency on new personal loans and guarantee losses on co-lent loans."),
    ("Growth and mix", "disbursement run rate and the share of checkout finance."),
    ("Fee yield", "processing, servicing and guarantee premium as partners and pricing change."),
    ("Regulation", "any RBI change on default loss guarantees, co-lending or unsecured risk weights."),
    ("Capital and funding", "CRAR after the infusion, borrowing cost and rating upgrades."),
):
    bullet(lead, text)

# ---------------- financials ----------------
head("FINANCIALS")
add_financials()

head("DISCLAIMER")
para("This note on Social Worth Technologies Limited is prepared for internal research use from the Red Herring Prospectus "
     "dated December 4, 2026 and our estimates; price band, lot size, anchor allocation, allotment and listing dates are from "
     "press reports. It is not investment advice and does not constitute an offer or solicitation to buy or sell any security. "
     "Forecasts rest on our assumptions, as the company gives no guidance, and actual results may differ materially. Peer and "
     "industry figures are as disclosed in the RHP and have not been independently verified. Investors should read the full "
     "Red Herring Prospectus, including the complete Risk Factors section, before making an investment decision.", 8)

doc.save(OUT)
print(OUT)
