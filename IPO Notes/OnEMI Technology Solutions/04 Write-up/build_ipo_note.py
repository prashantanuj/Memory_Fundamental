"""Build the OnEMI Technology Solutions (Kissht) IPO note, as of the offer. Forecast tables are read from the model workbook."""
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
run(p, "OnEMI Technology Solutions Limited (Kissht)", 14, True, NAVY)
para("Digital consumer lender with an NBFC subsidiary | Price Band: Rs 162-171/share | Issue: 30th April to 5th May 2026 (closed, listed)", 9, justify=False)
note("This note assesses the company as of the offer. The issue has closed and the shares listed on 8-May-2026. Financials run "
     "to 31-Dec-2025; results published after the offer are not used, so FY26 is our estimate.")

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
    ("Price band / offer price", "Rs 162-171 / Rs 171"),
    ("Face value", "Re 1"),
    ("Lot size", "87 shares (Rs 14,877 at cap)"),
    ("Anchor allocation", "about Rs 278 cr"),
    ("Issue period", "30-Apr to 5-May-2026"),
    ("Listing", "8-May-2026"),
    ("Exchanges", "BSE and NSE"),
    ("Issue size", "Rs 926 cr"),
    ("Fresh issue", "Rs 850 cr (4.97 cr shares)"),
    ("Offer for sale", "0.44 cr shares (Rs 76 cr)"),
    ("Post-issue shares", "17.91 cr (fully diluted)"),
    ("Post-issue market cap", "Rs 3,062 cr"),
    ("Credit rating (subsidiary)", "CRISIL A-, India Ratings A-, Acuite A- (Stable)"),
):
    cell_line(left, k + ": ", v)

cell_line(right, "BUSINESS OVERVIEW", "", 9, first=True)
for text in (
    "Kissht, founded in 2016, is a digital lending platform aimed at India's mass market: salaried, self-employed and small "
    "business borrowers. Its main product is the unsecured personal loan (up to Rs 5 lakh), and since FY24 it also gives "
    "loans against property (up to Rs 30 lakh).",
    "The listed company owns the platform and does marketing and customer acquisition; it does no underwriting. Loans are "
    "made by its wholly owned subsidiary Si Creva Capital Services, an RBI-registered middle-layer NBFC, on its own book and "
    "with seven lending partners. We therefore analyse OnEMI as an NBFC on consolidated figures.",
    "At 31-Dec-2025 assets under management (AUM) were Rs 5,956 cr (personal loans 94%, property loans 6%; 49% off the "
    "balance sheet), with 6.4 crore registered users, 1.1 crore customers served and 82 property-loan branches.",
    "FY25 profit after tax (PAT) was Rs 161 cr (RoE 17.7%) and 9M FY26 PAT was Rs 199 cr (RoE 23.5% annualised). CRAR of "
    "the lending subsidiary was 26.7%.",
):
    cell_line(right, "", text, 8.5, justify=True)
note("Source: Prospectus dated 5-May-2026 and our estimates. Lot size, anchor allocation, issue dates and listing date are from "
     "press reports.")

# ---------------- ownership and management ----------------
head("SHAREHOLDING PATTERN")
src = openpyxl.load_workbook(os.path.join(HERE, "..", "02 Data Collection", "OnEMI Technology Solutions - IPO Data Collection.xlsx"),
                             data_only=True)["Shareholding"]
HOLD = []
for r in src.iter_rows(min_row=5):
    name = r[0].value
    if name == "Total before fresh issue":
        break
    HOLD.append((name, r[1].value, r[3].value or 0))
PRE, OFS = sum(h[1] for h in HOLD), sum(h[2] for h in HOLD)
NEW = 49707602
POST = PRE + NEW
assert PRE == 129366300 and OFS == 4439788
small = [h for h in HOLD if h[1] < 1500000 and not h[0].startswith("Others")]
others = [h for h in HOLD if h[0].startswith("Others")][0]
main = [h for h in HOLD if h not in small and h != others]
main.append(("Other shareholders (incl. vested options and three smaller sellers)",
             others[1] + sum(h[1] for h in small), sum(h[2] for h in small)))
rows = [["Shareholder", "Pre-Offer %", "Post-Offer % (at cap)"]]
rows += [[n + (" (selling)" if s and not n.startswith("Other") else ""), f"{a / PRE * 100:.2f}", f"{(a - s) / POST * 100:.2f}"] for n, a, s in main]
rows.append(["New public shareholders (fresh issue and offer for sale)", "-", f"{(NEW + OFS) / POST * 100:.2f}"])
table(rows, first=4.3)
note("Fully diluted, including vested employee options. Post-offer is at Rs 171. The promoters, Ranvir Singh and Krishnan "
     "Vishwanathan, hold 32.3% before and 23.3% after the offer and are not selling.")

head("BOARD OF DIRECTORS AND SENIOR MANAGEMENT")
table([
    ["Name", "Designation"],
    ["Ranvir Singh", "Promoter; Chairman, CEO and Executive Director (IIT Bombay, IIM Bangalore; earlier McKinsey)"],
    ["Krishnan Vishwanathan", "Promoter; CFO and Executive Director (IIT Delhi, Yale MBA; earlier McKinsey)"],
    ["Piyush Kharbanda", "Nominee Director of Vertex Ventures; general partner there"],
    ["Sangeeta Tanwani", "Independent Director (earlier HSBC Middle East, Aditya Birla Fashion and Retail)"],
    ["Alok Bansal", "Independent Director (on the board of PB Fintech)"],
    ["Yogesh Chadha", "Independent Director; chartered accountant; also on the Si Creva board"],
    ["Shraddha Patangia", "Company Secretary and Compliance Officer"],
    ["Neha Shivran; Sandeep Kadam", "Senior management"],
], first=2.3, left=True)

# ---------------- industry ----------------
head("INDUSTRY OVERVIEW")
para("Per the industry report in the offer documents, India's systemic credit grew from Rs 138 lakh crore in FY20 to Rs 242 "
     "lakh crore in FY25 and is expected to reach Rs 488 lakh crore by FY30. The personal loan book grew from Rs 6.5 lakh crore "
     "to Rs 14.7 lakh crore over FY20-25 (about 18% CAGR) and is projected at Rs 36.5-39.6 lakh crore by FY30. Household "
     "credit was 45.6% of GDP, against 68.0% in the US and 73.9% in the UK.")
para("NBFC personal loans (Rs 3.6 lakh crore) and loans against property (Rs 2.5 lakh crore) are both projected to grow at "
     "30-32% a year to FY30, and digital lending to the mass market to reach Rs 4.1 lakh crore. The opportunity is large, but "
     "small unsecured loans are competitive, sensitive to the credit cycle and closely watched by the RBI.")

# ---------------- strengths ----------------
head("KEY STRENGTHS")
bullet("Fast growth", "AUM rose from Rs 1,268 cr in FY23 to Rs 4,087 cr in FY25 and Rs 5,956 cr in December 2025.")
bullet("Reach and repeat business", "A base of 6.4 crore registered users and 52,000 merchants; repeat customers held 51% of "
       "AUM in December 2025 (87% in FY23), so new-customer acquisition has widened.")
bullet("Two ways to earn", "Interest on the own book and sourcing and servicing fees on partner loans, which were 26% of 9M "
       "FY26 total income. Partner lending keeps capital needs low.")
bullet("High returns", "RoA on average AUM was 4.8% in FY25 and 5.3% annualised in 9M FY26, the highest in the peer set of "
       "the industry report.")
bullet("Provisioning", "Stage 3 cover was 86.9% and net NPA 0.38% in December 2025, with a management overlay of about Rs 136 "
       "cr on top of model provisions.")
bullet("Capital and ratings", "CRAR of 26.7% before the IPO money, and ratings raised to A- during FY26.")

# ---------------- business model ----------------
head("BUSINESS MIX AND OPERATIONS")
table([
    ["Metric", "FY23", "FY24", "FY25", "Dec-25 / 9M FY26"],
    ["AUM (Rs cr)", "1,268", "2,604", "4,087", "5,956"],
    ["  Personal loans", "1,268", "2,604", "4,011", "5,612"],
    ["  Loans against property", "-", "1", "76", "343"],
    ["  On the balance sheet", "451", "1,475", "2,475", "3,045"],
    ["  Off balance sheet (partners)", "817", "1,129", "1,612", "2,911"],
    ["Disbursements (Rs cr)", "11,758", "18,531", "9,858", "8,856"],
    ["Average ticket size (Rs)", "7,172", "14,721", "31,808", "25,557"],
    ["AUM from repeat customers", "87.4%", "84.7%", "73.3%", "50.6%"],
    ["Registered users (crore)", "3.14", "4.31", "5.32", "6.37"],
    ["Customers served (crore)", "0.64", "0.82", "0.92", "1.12"],
    ["Property-loan branches", "-", "2", "62", "82"],
    ["Permanent employees", "570", "676", "-", "1,958"],
], first=2.7)
para("In 9M FY26, 68% of customers earned Rs 25,000-75,000 a month and 63% lived in the top 50 cities. The average contractual "
     "tenure lengthened from about 3 months in FY24 to 14 months, which is why disbursements fell in FY25 while AUM still grew "
     "57%. The average loan against property was Rs 4.8 lakh at a lending rate of 21.4%. By region, South was 35% of AUM, West "
     "26%, North 20%, East 13% and Central 5%. Only 11% of new applicants and 74% of repeat applicants were approved.")

# ---------------- financials ----------------
head("FINANCIAL PERFORMANCE")
table([
    ["Metric (Rs cr)", "FY23", "FY24", "FY25", "9M FY26"],
    ["Interest on loans", "675", "1,211", "994", "916"],
    ["Net interest income", "619", "1,142", "830", "710"],
    ["Fees and other operating income", "310", "463", "343", "644"],
    ["Operating expense (excl. guarantee loss)", "428", "669", "583", "640"],
    ["Credit cost (impairment + guarantee loss)", "493", "695", "389", "472"],
    ["Profit after tax", "28", "197", "161", "199"],
    ["Operating cost / average AUM", "-", "34.56%", "17.43%", "16.99%*"],
    ["Credit cost / average AUM", "-", "35.91%", "11.62%", "12.53%*"],
    ["Cost of borrowing (company basis)", "21.26%", "11.71%", "14.35%", "15.43%*"],
    ["Return on average AUM", "-", "10.19%", "4.80%", "5.29%*"],
    ["Return on equity", "6.93%", "28.78%", "17.74%", "23.51%*"],
    ["Diluted EPS (Rs)", "2.50", "15.54", "12.79", "15.16"],
], first=2.9)
note("From the Prospectus; ratios on average AUM are ours. *Annualised; EPS is not. FY24 ratios on AUM are inflated by very "
     "short loans that year.")
para("PAT was Rs 197 cr in FY24, fell 19% to Rs 161 cr in FY25 as the company moved to longer loans, and reached Rs 199 cr in "
     "the first nine months of FY26. The Prospectus gives no 9M FY25 comparative. Fee income has risen fastest, because "
     "off-balance-sheet AUM grew 81% in nine months. Both operating cost and credit cost are very high against average AUM, "
     "and the returns depend on lending rates that are also high (about 31% on the own book before processing fees).")

head("ASSET QUALITY, FUNDING AND CAPITAL")
table([
    ["Metric", "Mar-23", "Mar-24", "Mar-25", "Dec-25"],
    ["Gross Stage 3", "0.05%", "0.79%", "2.89%", "2.90%"],
    ["Net Stage 3 (company basis)", "0.00%", "0.00%", "0.25%", "0.38%"],
    ["Stage 3 provision coverage", "100.00%", "100.00%", "91.48%", "86.88%"],
    ["Stage 2 share", "19.55%", "9.88%", "3.53%", "3.90%"],
    ["Loans written off in the period (Rs cr)", "259", "349", "438", "295"],
    ["Guarantee loss charge (Rs cr)", "194", "74", "62", "127"],
    ["Bounce rate", "20.11%", "18.96%", "14.98%", "13.63%"],
    ["Total borrowings (Rs cr)", "388", "784", "1,508", "2,048"],
    ["Debt / equity (x)", "0.69", "0.97", "1.50", "1.63"],
    ["CRAR (Si Creva)", "21.13%", "25.77%", "25.18%", "26.69%"],
], first=2.9)
para("Headline asset quality needs to be read with three points. Heavy write-offs keep Stage 3 low: the charge was Rs 438 cr "
     "in FY25 against a closing own book of Rs 2,475 cr. Fast growth lowers the ratios. And losses on partner loans do not "
     "appear in Stage 3 but as a charge for default loss guarantees, which rose to Rs 127 cr in 9M FY26. The stage movement "
     "table for 9M FY26 in the Prospectus also shows write-offs of Rs 1,461 cr, which does not agree with the Rs 295 cr "
     "charge in the profit and loss account.")
para("At December 2025 debentures were 55% of borrowings, institution term loans 15%, bank loans 14%, securitisation 12% and "
     "commercial paper 4%. Borrowings rose to Rs 2,394 cr at March 2026. Its own borrowing rates ran from 10.0% to 14.75%, high for an NBFC, "
     "and the parent guarantees Rs 1,734 cr of the subsidiary's debt.")

# ---------------- risks ----------------
head("KEY RISKS")
bullet("Unsecured lending", "94% of AUM is unsecured. On our model, 1 percentage point more credit cost on AUM lowers FY28E "
       "profit by about 17%.")
bullet("Partner concentration", "Three lending partners held 94% of off-balance-sheet AUM in December 2025. Their pulling back "
       "would hit fee income quickly, and guarantee losses fall on the group.")
bullet("Regulation", "Digital lending, default loss guarantees and unsecured credit rules are still changing. High lending "
       "rates invite scrutiny.")
bullet("Funding cost", "The A- rating leaves borrowing costly and exposed to a tighter liquidity market.")
bullet("Past regulatory matters", "Si Creva was earlier classified as a High Risk Financial Institution by FIU-IND for "
       "non-compliance under the anti-money-laundering law (the company says this is resolved), and received an Enforcement "
       "Directorate summons in March 2023, with no further communication since.")
bullet("Collections and reputation", "The subsidiary has filed 33,272 cheating complaints (Rs 387 cr) against defaulting "
       "borrowers.")
bullet("Litigation of management", "The CEO faces income tax demands of Rs 25 cr under appeal; an independent director is a "
       "party to a bank recovery case on a guarantee.")
bullet("Disclosure consistency", "The write-off figures differ within the Prospectus, and its peer table shows a P/BV of 0.91x "
       "that leaves out the preference shares converted before the offer.")

# ---------------- offer and valuation ----------------
head("IPO STRUCTURE AND USE OF PROCEEDS")
para("The offer had a fresh issue of Rs 850 cr and an offer for sale of 0.44 cr shares (Rs 76 cr at the cap) by existing "
     "investors, led by Ammar (0.12 cr shares) and Vertex Ventures (0.08 cr). The sellers' average cost ranged from about Rs 16 "
     "to Rs 124 a share. Of the net fresh money of Rs 794 cr, Rs 637.5 cr goes into Si Creva as Tier I capital in FY27 and Rs "
     "156.6 cr is for general corporate purposes. Offer expenses borne by the company are Rs 56 cr.")

head("VALUATION")
table([
    ["At cap price of Rs 171", "Pre-issue", "Post-issue"],
    ["Shares, fully diluted (cr)", "12.94", "17.91"],
    ["Market capitalisation (Rs cr)", "2,212", "3,062"],
    ["Net worth, Dec-25 (Rs cr)", "1,254", "2,048"],
    ["Book value per share (Rs)", "96.96", "114.39"],
    ["P/BV on Dec-25 book (x)", "1.76", "1.49"],
    ["P/ABV on Dec-25 book (x)", "1.78", "1.50"],
    ["P/E on FY25 earnings (x)", "13.8", "19.1"],
], first=3.1)
note("Post-issue net worth adds the fresh issue net of Rs 56 cr of costs. Adjusted book deducts net Stage 3 loans.")

pat, bv, abv = row("PL", "Profit After Tax (PAT = PBT - Tax)"), row("Ratios", "Book Value per Share (Rs)"), \
    row("Ratios", "Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares")
roa = row("Ratios", "ROAA")
roe = row("Ratios", "ROAE (%) = ROAA x Leverage")
aum = [v / 10 for v in row("Ratios", "Memo: AUM")]
table([
    ["Our estimates (Rs cr)", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E"],
    ["AUM"] + [fmt(v, "n") for v in aum[1:]],
    ["Profit after tax"] + [fmt(v, "n") for v in pat[1:]],
    ["RoA"] + [fmt(v, "p") for v in roa[1:]],
    ["RoE"] + [fmt(v, "p") for v in roe[1:]],
    ["P/BV at Rs 171 (x)"] + [fmt(171 / v, "d") for v in bv[1:]],
    ["P/ABV at Rs 171 (x)"] + [fmt(171 / v, "d") for v in abv[1:]],
    ["P/E at Rs 171, post-issue shares (x)"] + [fmt(MCAP / v, "d") for v in pat[1:]],
], first=2.8)
note("FY25A and FY26E P/BV and P/ABV are on pre-issue book; FY27E onwards include the IPO money.")

head("PEER COMPARISON")
table([
    ["Company", "AUM Dec-25 (Rs cr)", "GNPA", "NNPA", "PCR", "RoA on AUM FY25", "RoE FY25", "P/BV (x)", "P/E (x)"],
    ["OnEMI (at cap)", "5,956", "2.90%", "0.38%", "86.9%", "4.80%", "17.74%", "1.70", "19.1"],
    ["Bajaj Finance", "4,84,477", "1.21%", "0.47%", "61.3%", "4.49%", "19.11%", "5.92", "34.4"],
    ["Cholamandalam", "2,27,770", "4.63%", "3.13%", "33.4%", "2.52%", "19.71%", "5.57", "31.0"],
    ["HDB Financial", "1,14,853", "2.81%", "1.25%", "55.6%", "2.20%", "14.72%", "3.39", "24.7"],
    ["SBI Cards", "57,213", "2.86%", "1.28%", "56.1%", "3.59%", "14.82%", "4.63", "33.3"],
], first=1.5, size=7.5)
note("Peers as disclosed in the Prospectus (prices of 24-Apr-2026, on FY25 book and earnings); definitions differ by company. "
     "OnEMI is on FY25 book plus the net fresh issue. The Prospectus states there is no direct listed peer.")

head("VALUATION AND RATING: UNRATED")
para(f"At the cap price OnEMI was offered at 1.49x post-issue December 2025 book and {171 / abv[3]:.2f}x FY27E adjusted book on "
     f"our estimates, falling to {171 / abv[4]:.2f}x on FY28E. This is far below the four listed companies in the Prospectus, "
     "whose P/BV ranges from 3.39x to 5.92x (average 4.88x). Those are much larger, better rated lenders, mostly with secured "
     "books, so they are a poor yardstick.")
para("A deep discount is reasonable given the unsecured book, the A- rating, high credit and operating cost and the reliance on "
     f"three partners. Against it, we estimate PAT rising from Rs {pat[1]:,.0f} cr in FY25 to Rs {pat[3]:,.0f} cr in FY27E and "
     f"Rs {pat[5]:,.0f} cr in FY29E, with RoE of {roe[3] * 100:.1f}% in FY27E and {roe[5] * 100:.1f}% in FY29E after the "
     "dilution. In our view the offer price was modest for that return profile and left room for some slippage, but credit cost "
     "is the deciding factor. We do not assign a rating or a target price.")

head("KEY MONITORABLES")
for lead, text in (
    ("Credit cost", "early delinquency on new personal loans and the guarantee charge on partner loans."),
    ("Growth and mix", "disbursement run rate and the share of loans against property."),
    ("Fee yield", "sourcing and servicing rates and the spread of business across partners."),
    ("Regulation", "any RBI change on default loss guarantees, co-lending, lending rates or unsecured risk weights."),
    ("Capital and funding", "CRAR after the infusion, borrowing cost and rating upgrades."),
):
    bullet(lead, text)

# ---------------- financials ----------------
head("FINANCIALS")
add_financials()

head("DISCLAIMER")
para("This note on OnEMI Technology Solutions Limited is prepared for internal research use from the Prospectus dated May 5, "
     "2026 and our estimates. It is written after the close of the offer and as of the offer; later results and market prices "
     "are not used. Lot size, anchor allocation, issue dates and listing date are from press reports. It is not investment "
     "advice and does not constitute an offer or solicitation to buy or sell any security. Forecasts rest on our assumptions, "
     "as the company gives no guidance, and actual results may differ materially. Peer and industry figures are as disclosed in "
     "the offer documents and have not been independently verified. Investors should read the full Prospectus, including the "
     "complete Risk Factors section, before making an investment decision.", 8)

doc.save(OUT)
print(OUT)
