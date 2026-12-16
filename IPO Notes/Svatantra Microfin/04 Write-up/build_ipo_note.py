"""Build the Svatantra Microfin IPO note. Forecast tables are read from the model workbook."""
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
run(p, "Svatantra Microfin Limited", 14, True, NAVY)
para("NBFC-MFI with affordable housing finance | Price Band: Rs 104-110/share | Issue Open: 16th to 18th December 2026", 9, justify=False)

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
    ("Price band", "Rs 104-110"),
    ("Face value", "Rs 10"),
    ("Lot size", "136 shares (Rs 14,960 at cap)"),
    ("Anchor bidding", "15-Dec-2026"),
    ("Issue period", "16 to 18-Dec-2026"),
    ("Listing", "BSE and NSE, ~23-Dec-2026"),
    ("Issue size", "Rs 2,115 cr"),
    ("Fresh issue", "Rs 1,365 cr"),
    ("Offer for sale", "Rs 750 cr"),
    ("Post-issue shares", "92.72-93.43 cr"),
    ("Post-issue market cap", "Rs 9,717-10,199 cr"),
    ("Book running lead managers", "Axis Capital, Avendus, IIFL Capital, Kotak Mahindra Capital, SBI Capital Markets"),
    ("Registrar", "MUFG Intime India"),
    ("Credit rating", "CRISIL AA and CARE AA (Stable)"),
):
    cell_line(left, k + ": ", v)

cell_line(right, "BUSINESS OVERVIEW", "", 9, first=True)
for text in (
    "Svatantra Microfin is the second largest NBFC-MFI in India by microfinance AUM. It was the first institution to "
    "receive the NBFC-MFI licence and is promoted by Ananya Birla and Antimatter Media. Besides joint-liability and "
    "individual microfinance loans, it offers affordable housing loans and loans against property through its wholly "
    "owned subsidiary, Svatantra Micro Housing Finance.",
    "As of 30-Sep-2026 assets under management (AUM) were Rs 25,933 cr (microfinance 88%, housing 12%), served through "
    "2,410 branches in 23 states and union territories with 44.2 lakh active borrowers. It bought Chaitanya India Fin "
    "Credit in November 2023 and has since merged it, along with Svatantra Holdings, into itself.",
    "FY26 PAT was Rs 649 cr (RoE 15.6%). H1FY27 PAT was Rs 695 cr against Rs 159 cr a year earlier, as credit cost "
    "fell and lending resumed after the industry stress. CRAR was 22.0% before the fresh issue.",
):
    cell_line(right, "", text, 8.5, justify=True)
note("Source: RHP dated 10-Dec-2026 and our estimates. The price band advertisement was not obtained: price band, lot "
     "size, allotment and listing dates are from press reports. Share count and market cap are shown at cap and floor price.")

# ---------------- ownership and management ----------------
head("SHAREHOLDING PATTERN")
table([
    ["Shareholder", "Pre-Offer %", "Post-Offer % (at cap)"],
    ["Antimatter Media (promoter)", "33.49", "29.09"],
    ["Ananya Birla (promoter)", "26.48", "23.00"],
    ["Neerja Birla (promoter group)", "0.26", "0.23"],
    ["Violicina Limited, an Advent affiliate (selling)", "28.02", "19.12"],
    ["Multiples Private Equity Fund III (selling)", "6.05", "4.13"],
    ["Multiples Private Equity Gift Fund IV (selling)", "2.79", "1.90"],
    ["Multiples Private Equity Fund IV (selling)", "2.61", "1.78"],
    ["Others, including ESOP holders and new public shareholders", "0.30", "20.75"],
], first=4.3)
note("Pre-offer as in the RHP (fully diluted). Post-offer is our estimate on 92.72 cr shares, assuming full subscription at "
     "Rs 110. Promoters do not sell; promoters and promoter group hold 60.2% before the offer and about 52.3% after.")

head("BOARD OF DIRECTORS AND KEY MANAGERIAL PERSONNEL")
table([
    ["Name", "Designation"],
    ["Ananya Birla", "Chairperson and Non-Executive Director; promoter; director of Grasim and Hindalco"],
    ["Vineet Bijendra Chattree", "Managing Director, director since 2017 (earlier senior president, Aditya Birla Management Corporation)"],
    ["Anand Rao", "Joint Managing Director from June 2026 (earlier managing director, Chaitanya India Fin Credit)"],
    ["Shweta Jalan", "Non-Executive Director (nominee of Violicina; Advent India)"],
    ["Renuka Ramnath", "Non-Executive Director (nominee of Multiples)"],
    ["N G Shankar, Mamta Suri, Balasubramanian Ganesh, Mathew Joseph, Ashish Razdan", "Independent Directors"],
    ["Vrushali Mahajan", "Chief Financial Officer (with the company since 2015)"],
    ["Surinder Kumar Bhatia", "Company Secretary and Chief Compliance Officer"],
], first=2.6, left=True)

# ---------------- industry ----------------
head("INDUSTRY OVERVIEW")
para("Per the industry report in the RHP, microfinance AUM grew from Rs 11,700 cr in FY09 to Rs 3,28,400 cr in September "
     "2026 and is projected to grow at an 18-20% CAGR over FY26-29, with NBFC-MFIs faster at 20-22%. The sector has come "
     "through a sharp stress cycle that began in September 2024: industry RoA fell from 4.54% to a loss in FY25 and "
     "recovered only to 0.74% in FY26, when credit cost was 5.1%. The report projects credit cost of 3.6% and RoA of 2.6% "
     "in FY27.")
para("Tighter limits on borrower indebtedness and on the number of lenders per borrower should make this cycle of growth "
     "steadier than the last. The business remains exposed to local events, loan waiver talk and state legislation, and "
     "returns have swung widely from year to year.")

# ---------------- strengths ----------------
head("KEY STRENGTHS")
bullet("Scale with fast growth", "Microfinance AUM grew at a 20.9% CAGR over FY24-26, the fastest among large NBFC-MFI peers "
       "per the industry report, and was 46% higher year on year in September 2026.")
bullet("Better asset quality than peers", "Microfinance gross Stage 3 was 0.92% in September 2026 and 1.19% in March 2026, the "
       "lowest among listed MFI peers. Credit cost stayed near 3.4% in FY26 against a peer figure of 4.29%.")
bullet("Low cost of funds", "Incremental borrowing cost fell from 9.60% in FY24 to 7.75% in H1FY27, with CRISIL and CARE AA "
       "ratings and 52 lenders.")
bullet("Backing and capital", "Aditya Birla group legacy through the promoter, with Advent and Multiples as investors. Equity of "
       "Rs 867 cr in FY25 and Rs 500 cr in FY26 was raised before this offer.")
bullet("Secured second engine", "Housing and LAP AUM of Rs 3,078 cr grew 28% year on year with gross Stage 3 of 2.46% in September 2026 (3.03% a year earlier).")

# ---------------- business model ----------------
head("BUSINESS MIX AND OPERATIONS")
table([
    ["Metric", "FY24", "FY25", "FY26", "Sep-25 / H1FY26", "Sep-26 / H1FY27"],
    ["AUM (Rs cr)", "16,472", "17,174", "23,818", "18,062", "25,933"],
    ["  Microfinance (Rs cr)", "14,438", "14,902", "21,093", "15,650", "22,855"],
    ["  Housing and LAP (Rs cr)", "2,034", "2,272", "2,725", "2,412", "3,078"],
    ["Disbursements (Rs cr)", "9,730", "13,192", "20,242", "7,326", "10,352"],
    ["Active borrowers (lakh)", "41.4", "40.7", "43.1", "40.2", "44.2"],
    ["Branches", "1,840", "2,065", "2,253", "2,162", "2,410"],
    ["Microfinance ticket size (Rs)", "46,449", "53,731", "59,261", "55,042", "61,655"],
    ["Assigned and co-lent, % of AUM", "14.3%", "12.6%", "11.4%", "11.1%", "9.1%"],
], first=2.5)
para("Bihar (20%), Uttar Pradesh (16%), Maharashtra (14%) and Karnataka (12%) make up 62% of AUM. Borrower quality has "
     "improved on the measures disclosed: 44% of joint-liability AUM in September 2026 was to borrowers with no other "
     "lender (31% in March 2024), and those with three or more other lenders fell from 24% to under 3%. On the other side, "
     "the share of AUM to borrowers with unsecured debt of Rs 1-2 lakh rose from 36% to 48%, and ticket size is up a third "
     "since FY24.")

# ---------------- financials ----------------
head("FINANCIAL PERFORMANCE")
table([
    ["Metric (Rs cr)", "FY24", "FY25", "FY26", "H1FY26", "H1FY27"],
    ["Interest income", "2,210", "3,161", "3,743", "1,680", "2,646"],
    ["Net interest income", "1,243", "1,920", "2,496", "1,103", "1,861"],
    ["Gain on direct assignment", "186", "237", "329", "101", "91"],
    ["Operating expense", "629", "1,140", "1,461", "672", "908"],
    ["Impairment", "416", "528", "623", "361", "215"],
    ["Profit after tax", "345", "445", "649", "159", "695"],
    ["Portfolio yield", "19.71%", "21.64%", "20.70%", "21.60%*", "23.66%*"],
    ["NII / average AUM", "9.75%", "11.41%", "12.18%", "12.52%*", "14.96%*"],
    ["Opex / average AUM", "4.93%", "6.78%", "7.13%", "7.62%*", "7.30%*"],
    ["Cost to income", "41.99%", "50.60%", "49.73%", "54.12%", "45.01%"],
    ["Credit cost / average AUM", "3.26%", "3.14%", "3.04%", "4.10%*", "1.72%*"],
    ["Return on average AUM", "2.71%", "2.65%", "3.17%", "1.80%*", "5.60%*"],
    ["Return on equity", "18.12%", "15.00%", "15.63%", "8.70%*", "27.28%*"],
    ["EPS (Rs)", "7.21", "8.18", "9.17", "2.24", "8.66"],
    ["Net asset value per share (Rs)", "40.65", "50.27", "58.82", "52.52", "67.76"],
], first=2.3)
note("From the RHP. *Half-year ratios annualised by us by doubling the RHP figure. EPS is not annualised.")
para("The H1FY27 jump has three sources: NII rose 69% on a 44% larger book and a higher yield, operating expense grew only "
     "35%, and impairment fell 40%. It is not all recurring. H1FY26 was a stressed base, and a half-year credit cost of "
     "1.72% annualised is well below the company's own 3.0-3.3% of the last three years.")
para("Upfront gains on direct assignment were 38% of FY26 pre-tax profit (41% in FY24), which the RHP lists as a risk. The "
     "share fell to 10% in H1FY27, so the quality of the latest half is better on this count. Assigned assets are 9% of AUM.")
para("Operating expense rose sharply after the Chaitanya acquisition, from 4.93% of average AUM in FY24 to 7.13% in FY26. "
     "H1FY27 also carries a credit guarantee fee of Rs 77 cr and ESOP cost of Rs 28 cr.")

head("ASSET QUALITY, FUNDING AND CAPITAL")
table([
    ["Metric", "FY24", "FY25", "FY26", "Sep-25", "Sep-26"],
    ["Gross Stage 3", "2.00%", "2.34%", "1.37%", "2.10%", "1.12%"],
    ["Net Stage 3", "0.42%", "0.67%", "0.48%", "0.66%", "0.43%"],
    ["Stage 3 provision coverage", "79.26%", "71.75%", "65.10%", "69.08%", "62.23%"],
    ["Stage 2 share", "0.78%", "1.72%", "0.69%", "1.23%", "0.69%"],
    ["Loans written off (Rs cr)", "321", "475", "643", "372", "163"],
    ["Microfinance collection efficiency", "97.77%", "96.93%", "96.21%", "95.36%", "98.68%"],
    ["Total borrowings (Rs cr)", "12,917", "11,988", "18,613", "12,936", "19,122"],
    ["Debt / equity (x)", "5.45", "3.36", "3.93", "3.47", "3.50"],
    ["CRAR (company)", "19.25%", "26.33%", "23.12%", "25.21%", "22.01%"],
    ["CRAR (housing subsidiary)", "34.76%", "31.93%", "29.11%", "31.17%", "28.39%"],
], first=2.6)
para("Reported asset quality is strong, but it is helped by write-offs (Rs 643 cr in FY26, about 3% of the average book) and "
     "by the pace of new lending: H1FY27 disbursements were Rs 10,352 cr against a book of Rs 25,933 cr. Coverage on Stage 3 "
     "has come down from 79% to 62%. Borrowings are 84% floating rate and term loans from banks are 82% of the total. We "
     "assume gross Stage 3 of 1.3-1.8% and credit cost of 2.0-2.5% over FY27E-29E.")

# ---------------- risks ----------------
head("KEY RISKS")
bullet("Unsecured rural lending", "Microfinance is 88% of AUM and unsecured. A repeat of the FY25 stress would hit growth, "
       "credit cost and capital together; our model puts a 200 bp rise in credit cost at about a third of FY28E profit.")
bullet("State concentration", "Four states hold 62% of AUM, with Bihar and Uttar Pradesh alone at 36%. Floods, local "
       "disruption or state laws on recovery can affect collections.")
bullet("Dependence on assignment income", "Upfront gains can fall if the volume of assignment, its pricing or the accounting "
       "rules change.")
bullet("Low through-cycle record", "The current size and mix date only from FY24, after an acquisition and two mergers; "
       "comparatives are restated and the auditors draw attention to this.")
bullet("Audit and compliance remarks", "Earlier auditors reported modifications under other legal requirements and the CARO "
       "order for FY24-26.")
bullet("Funding and rates", "No deposits; reliance on bank loans. Operating cash flow is negative as the book grows.")
bullet("Name and logo", "The company does not own the trademark registration for its name and logo.")
bullet("Litigation", "41 tax matters against the company (total quantified claims Rs 10 cr) and three regulatory actions against "
       "directors; the housing subsidiary is itself the complainant in 3,518 criminal proceedings.")

# ---------------- offer and valuation ----------------
head("IPO STRUCTURE AND USE OF PROCEEDS")
para("The offer of Rs 2,115 cr has a fresh issue of Rs 1,365 cr and an offer for sale of Rs 750 cr, cut from Rs 3,000 cr in "
     "the draft prospectus of August 2026. Violicina is selling Rs 532 cr and three Multiples funds Rs 218 cr; their stated "
     "cost is Rs 66.93 a share. The net fresh proceeds add Tier I capital for onward lending. Up to Rs 12 cr is reserved "
     "for employees. No equity dividend is assumed. Offer expenses are not yet disclosed; we assume Rs 55 cr to the company.")

head("VALUATION")
table([
    ["At cap price of Rs 110", "Pre-issue", "Post-issue"],
    ["Shares outstanding (cr)", "80.31", "92.72"],
    ["Market capitalisation (Rs cr)", "8,834", "10,199"],
    ["Net worth, Sep-26 (Rs cr)", "5,459", "6,824"],
    ["Book value per share (Rs)", "67.76", "73.60"],
    ["P/BV on Sep-26 book (x)", "1.62", "1.49"],
    ["P/ABV on Sep-26 book (x)", "1.65", "1.52"],
    ["P/E on FY26 earnings (x)", "13.6", "15.7"],
], first=3.1)
note("Post-issue net worth adds the Rs 1,365 cr fresh issue before issue costs. Pre-issue book value per share is the RHP "
     "figure on fully diluted shares; adjusted book deducts net Stage 3 loans.")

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
    ["P/BV at Rs 110 (x)"] + [fmt(110 / v, "d") for v in bv[2:]],
    ["P/ABV at Rs 110 (x)"] + [fmt(110 / v, "d") for v in abv[2:]],
    ["P/E at Rs 110, post-issue shares (x)"] + [fmt(MCAP / v, "d") for v in pat[2:]],
], first=3.1)
note("FY26A multiples are on the FY26 book and post-issue market cap; FY26A book value excludes the fresh issue.")

head("PEER COMPARISON")
table([
    ["Company (FY26)", "AUM (Rs cr)", "GNPA", "Opex/ AUM", "Credit cost", "Cost/ income", "CRAR", "RoE", "P/BV (x)", "P/E (x)"],
    ["Svatantra (at cap)", "23,818", "1.37%", "7.13%", "3.04%", "49.73%", "23.12%", "15.63%", "1.69", "15.7"],
    ["CreditAccess Grameen", "29,590", "3.17%", "5.10%", "6.74%", "32.50%", "24.40%", "10.67%", "2.02", "20.1"],
    ["Muthoot Microfin", "14,006", "3.89%", "6.70%", "3.50%", "57.00%", "23.92%", "6.21%", "0.94", "15.5"],
    ["Satin Creditcare", "15,174", "3.12%*", "6.59%", "3.55%", "49.80%", "25.39%", "12.28%", "0.94", "8.0"],
], first=1.45, size=7.5)
note("Peers as disclosed in the RHP; prices of 2-Dec-2026 on March 2026 book; definitions differ by company. *Satin standalone. "
     "Svatantra P/BV is pro forma on March 2026 net worth plus the net fresh issue.")

head("VALUATION AND RATING: UNRATED")
para(f"At the cap price Svatantra is offered at 1.69x pro forma March 2026 book and 1.49x post-issue September 2026 book, and "
     f"at {110 / abv[4]:.2f}x FY28E adjusted book on our estimates. That is below CreditAccess Grameen (2.02x), the larger "
     "and longer-listed leader, and well above Muthoot Microfin and Satin (both 0.94x).")
para("The premium to the smaller peers has support: higher FY26 RoE, the lowest reported gross Stage 3 and a low cost of "
     f"funds. We estimate RoE of {roe[3] * 100:.1f}% in FY27E and {roe[5] * 100:.1f}% by FY29E. In our view the price is "
     "reasonable for the record shown, but FY27 is a recovery year and the multiple on forward book depends on credit cost "
     "staying near 2-2.5%, below the FY24-26 level. We do not assign a rating or a target price.")

head("KEY MONITORABLES")
for lead, text in (
    ("Credit cost", "early delinquency on FY27 disbursements and collection efficiency in Bihar and Uttar Pradesh."),
    ("Yield and margin", "whether the H1FY27 spread holds as competition returns."),
    ("Operating cost", "return of the cost ratio towards the pre-acquisition level."),
    ("Income quality", "share of profit from direct assignment gains."),
    ("Capital and funding", "CRAR after deployment of the fresh capital, borrowing cost and rating movement."),
):
    bullet(lead, text)

# ---------------- financials ----------------
head("FINANCIALS")
add_financials()

head("DISCLAIMER")
para("This note on Svatantra Microfin Limited is prepared for internal research use from the Red Herring Prospectus dated "
     "December 10, 2026 and our estimates; price band, lot size, allotment and listing dates are from press reports. It is "
     "not investment advice and does not constitute an offer or solicitation to buy or sell any security. Forecasts rest on "
     "our assumptions, as the company gives no guidance, and actual results may differ materially. Peer and industry "
     "figures are as disclosed in the RHP and have not been independently verified. Investors should read the full Red "
     "Herring Prospectus, including the complete Risk Factors section, before making an investment decision.", 8)

doc.save(OUT)
print(OUT)
