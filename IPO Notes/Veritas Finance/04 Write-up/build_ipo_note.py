"""Build the Veritas Finance IPO note. Forecast tables are read from the model workbook."""
import os
import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
MODEL = os.path.join(HERE, "..", "03 Model", "Veritas Finance - Financial Model.xlsx")
OUT = os.path.join(HERE, "Veritas Finance IPO Note 07-12-2026.docx")
NAVY = RGBColor(0x1F, 0x38, 0x64)
YEARS = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E"]

wb = openpyxl.load_workbook(MODEL, data_only=True)


def row(tab, label, nth=1):
    seen = 0
    for r in wb[tab].iter_rows():
        if r[0].value == label:
            seen += 1
            if seen == nth:
                return [c.value for c in r[1:7]]
    raise KeyError(f"{tab}: {label}")


def fmt(v, kind):
    if v is None or v == "":
        return "-"
    if kind == "n":
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    if kind == "d":
        return f"{v:,.2f}"
    if kind == "p":
        return f"{v * 100:.2f}%"
    if kind == "x":
        return f"{v:.2f}x"


doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Inches(8.5), Inches(11)
sec.left_margin = sec.right_margin = Inches(0.6)
sec.top_margin = sec.bottom_margin = Inches(0.4)
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
normal.font.size = Pt(9.5)
normal.paragraph_format.space_after = Pt(3)
normal.paragraph_format.space_before = Pt(0)
normal.paragraph_format.line_spacing = 1.0
WIDTH = 7.3


def shade(cell, fill):
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear")
    s.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(s)


def run(p, text, size=None, bold=False, color=None, italic=False):
    r = p.add_run(text)
    r.bold, r.italic = bold, italic
    if size:
        r.font.size = Pt(size)
    if color:
        r.font.color.rgb = color
    return r


def para(text="", size=None, bold=False, color=None, justify=True, after=3, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    if justify:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    prev = p._p.getprevious()
    if prev is not None and prev.tag == qn("w:tbl") and not italic:
        p.paragraph_format.space_before = Pt(4)
    if text:
        run(p, text, size, bold, color, italic)
    return p


def head(text):
    p = para(justify=False)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.keep_with_next = True
    run(p, text, 10, True, NAVY)
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    for k, v in (("val", "single"), ("sz", "6"), ("space", "2"), ("color", "1F3864")):
        b.set(qn("w:" + k), v)
    bdr.append(b)
    p._p.get_or_add_pPr().insert(1, bdr)


def bullet(lead, text):
    p = para()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    run(p, "•  ")
    run(p, lead + ": ", bold=True)
    run(p, text)


def widths(t, ws):
    t.autofit = False
    for g, w in zip(t._tbl.tblGrid, ws):
        g.set(qn("w:w"), str(int(w * 1440)))
    for r in t.rows:
        for c, w in zip(r.cells, ws):
            c.width = Inches(w)


def table(rows, first=None, size=8.5, title=None, left=False):
    n = len(rows[0])
    first = first or (WIDTH / n)
    ws = [first] + [(WIDTH - first) / (n - 1)] * (n - 1)
    if title:
        p = para(justify=False, after=1)
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_before = Pt(3)
        run(p, title, 9, True, NAVY)
    t = doc.add_table(rows=len(rows), cols=n)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, vals in enumerate(rows):
        trPr = t.rows[i]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if i == 0:
            trPr.append(OxmlElement("w:tblHeader"))
        for j, v in enumerate(vals):
            c = t.cell(i, j)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.keep_with_next = i < len(rows) - 1 and len(rows) <= 25
            if j and not left:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            run(p, str(v), size, i == 0, RGBColor(255, 255, 255) if i == 0 else None)
            if i == 0:
                shade(c, "1F3864")
    widths(t, ws)
    return t


def note(text):
    para(text, 8, after=2, italic=True)


# ---------------- header ----------------
t = doc.add_table(rows=1, cols=3)
for j, (txt, al) in enumerate((("IPO NOTE", 0), ("UNRATED", 1), ("7th December 2026", 2))):
    c = t.cell(0, j)
    shade(c, "E2EFDA" if j == 1 else "DCE6F1")
    c.paragraphs[0].alignment = al
    c.paragraphs[0].paragraph_format.space_after = Pt(0)
    run(c.paragraphs[0], txt, 9, True, NAVY)
widths(t, [WIDTH / 3] * 3)

p = para(justify=False, after=0)
p.paragraph_format.space_before = Pt(4)
run(p, "Veritas Finance Limited", 14, True, NAVY)
para("Rural and semi-urban MSME, housing and vehicle lender | "
     "Price Band: Rs 333-351/share | Issue Opens: 9th December 2026", 9, justify=False)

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
    ("Price band", "Rs 333-351"),
    ("Face value", "Rs 10"),
    ("Lot size", "42 shares (Rs 14,742 at cap)"),
    ("Anchor bidding", "8-Dec-2026"),
    ("Issue period", "9 to 11-Dec-2026"),
    ("Allotment / listing", "~14-Dec / ~16-Dec-2026"),
    ("Issue size", "Rs 1,169-1,184 cr"),
    ("Fresh issue", "Rs 900 cr"),
    ("Offer for sale", "80.8 lakh shares (Rs 269-284 cr)"),
    ("Post-issue shares", "15.83-15.69 cr"),
    ("Post-issue market cap", "Rs 5,272-5,508 cr"),
    ("QIB portion", "Not more than 50%"),
    ("Book running lead managers", "ICICI Securities, IIFL Capital, JM Financial, SBI Capital"),
    ("Credit rating", "CARE AA- (Stable)"),
):
    cell_line(left, k + ": ", v)

cell_line(right, "BUSINESS OVERVIEW", "", 9, first=True)
for text in (
    "Veritas Finance, set up in 2015 and based in Chennai, is a non-deposit-taking NBFC lending to self-employed "
    "households and small businesses in rural and semi-urban India. Its core product is a small loan against "
    "self-occupied residential property for business use or home construction; affordable home loans (from October "
    "2022) and used commercial vehicle loans (from March 2024) were added later.",
    "As of 30-Sep-2026 loans (AUM) were Rs 10,547 cr, 94% secured, served through 466 branches across 10 states and "
    "one union territory, with 9,112 employees and 2.58 lakh active customers. AUM grew at a 26.3% CAGR over "
    "FY24-26 and 33.5% year on year to September 2026.",
    "FY26 PAT was Rs 330 cr (RoE 11.2%); H1FY27 PAT was Rs 209 cr, up 62% year on year as credit cost eased. "
    "Capital adequacy of 29.1%, all Tier I, is before the fresh issue. The company has no identifiable promoter.",
):
    cell_line(right, "", text, 8.5, justify=True)
note("Source: RHP dated 3-Dec-2026, price band advertisement and house estimates. Allotment and listing dates are "
     "indicative. Market cap and share count are shown at floor and cap price.")

# ---------------- ownership and management ----------------
head("SHAREHOLDING PATTERN")
table([
    ["Shareholder", "Pre-Offer %", "Post-Offer % (at cap)"],
    ["Norwest (voting rights capped at 4.99999%)", "21.56", "18.09"],
    ["Kedaara", "15.07", "12.64"],
    ["British International Investment (selling)", "10.32", "7.03"],
    ["D. Arulmany (MD & CEO)", "9.34", "7.83"],
    ["Lok Capital Growth Fund (selling)", "8.07", "3.92"],
    ["Multiples Private Equity Fund III", "7.72", "6.48"],
    ["Venus Investments", "7.72", "6.48"],
    ["Avendus", "2.90", "2.43"],
    ["Evolvence", "2.54", "2.13"],
    ["Sheela Pai Cole", "2.52", "2.12"],
    ["Others, including new public shareholders", "12.24", "30.85"],
], first=4.3)
note("Fully diluted basis: 13.33 cr shares pre-offer, 15.90 cr post-offer. Offer for sale: Lok Capital Growth Fund "
     "45.2 lakh shares, British International Investment 25.9 lakh, Vidya Arulmany 5.0 lakh, Growth Catalyst "
     "Partners 4.7 lakh.")

head("BOARD OF DIRECTORS AND KEY MANAGERIAL PERSONNEL")
table([
    ["Name", "Designation"],
    ["Mathew Joseph", "Chairman, Independent Director (earlier Chief Risk Officer, HDFC Bank)"],
    ["D. Arulmany", "Managing Director & CEO (earlier Aptus, Cholamandalam)"],
    ["Prakash Rayen J", "Executive Director, Business & Operations (from Jul-2026)"],
    ["Priyamvada Ramkumar", "Nominee Director (Lok Capital)"],
    ["Sudhir Narayanankutty Variyar", "Nominee Director (Multiples)"],
    ["Sankarson Banerjee", "Independent Director"],
    ["Susan Thomas", "Independent Director"],
    ["Naveen Raj R", "Chief Financial Officer (from Mar-2025; earlier Five-Star Business Finance)"],
    ["Dheeraj Mohan", "Chief Operating Officer and Head, Investor Relations"],
    ["M Mahesh", "Chief Treasury Officer"],
    ["V Aruna", "Company Secretary and Compliance Officer"],
], first=2.2, left=True)

# ---------------- industry ----------------
head("INDUSTRY OVERVIEW")
para("Per the industry report in the RHP, MSME credit demand was about Rs 192 tn in FY26, of which only 26-27% was "
     "met by formal lenders, leaving a gap of about Rs 100 tn. MSME lending stood at about Rs 51.5 tn in March 2026 "
     "and is projected to grow at a 21-22% CAGR over FY26-29, against 13-15% for systemic credit. Secured MSME "
     "credit, the segment closest to Veritas, is projected to rise from Rs 15.4 tn to Rs 25-26 tn (18-19% CAGR). "
     "Commercial vehicle finance is projected to grow from Rs 6.4 tn to Rs 8.7-9.2 tn (11-13% CAGR).")
para("The opportunity is large, but the borrower segment is sensitive to local cash-flow shocks and over-leverage, "
     "and competition comes from other NBFCs, housing finance companies, small finance banks, microfinance lenders "
     "and informal moneylenders.")

# ---------------- strengths ----------------
head("KEY STRENGTHS")
bullet("Secured, granular book", "94% of AUM is secured. The core rural business and home construction loan has an "
       "average ticket of Rs 5.3 lakh and a loan-to-value of 39% on FY26 disbursements, against self-occupied "
       "property.")
bullet("High yields support returns despite high operating cost", "Spread has held near 12% (12.8% in FY24, 12.0% "
       "in H1FY27) and NIM was 13.7% in H1FY27.")
bullet("Underwriting built for thin-file borrowers", "Cash-flow assessment, document checks, community reference "
       "checks and an in-house scorecard; 89% of customers are self-employed and 13% were new to credit.")
bullet("Capital and liquidity", "CRAR of 29.1% (all Tier I) and debt/equity of 2.7x before the issue; LCR of 188% "
       "and positive cumulative asset-liability gaps in buckets up to five years.")
bullet("Funding costs coming down", "Cost of borrowing fell from 9.94% in FY25 to 8.86% in H1FY27; 73% of "
       "borrowings are floating rate.")
bullet("Experienced management and institutional shareholders", "The MD & CEO has more than 25 years in lending; "
       "shareholders include Norwest, Kedaara, British International Investment and Multiples.")

# ---------------- business model ----------------
head("BUSINESS MIX AND DISTRIBUTION")
table([
    ["Product", "Share of AUM, Sep-26", "Avg ticket, FY26 (Rs lakh)", "Yield on disb., FY26", "LTV, FY26"],
    ["Rural business and home construction", "61.4%", "5.3", "21.86%", "38.75%"],
    ["Affordable home loans", "22.3%", "11.6", "16.29%", "42.38%"],
    ["Used commercial vehicle loans", "10.3%", "5.9", "18.56%", "77.53%"],
    ["Working capital loans (unsecured)", "5.9%", "-", "-", "-"],
], first=2.7)
para("The mix is changing quickly. The core rural product was 74.9% of AUM in FY24 and 61.4% in September 2026, as "
     "affordable home and used vehicle loans scaled up. Both new products carry lower yields than the core book, so "
     "the shift should keep pulling down blended yield. Used vehicle AUM grew 153% in FY26 and has yet to season.")
para("Tamil Nadu (42.3% of AUM), Andhra Pradesh (20.2%), Karnataka (12.9%) and Telangana (11.3%) dominate; with "
     "West Bengal, five states make up 92.5%. The company is expanding into contiguous and newer markets, including "
     "Bihar, Chhattisgarh and Uttar Pradesh. Core loans are sourced mainly in-house, while direct selling agents are "
     "used for home and vehicle loans: their share of disbursements rose from 12.5% in FY24 to 27.8% in H1FY27. "
     "Digital modes account for 96.5% of collections.")

# ---------------- financials ----------------
head("FINANCIAL PERFORMANCE")
table([
    ["Metric (Rs cr)", "FY24", "FY25", "FY26", "H1FY26", "H1FY27"],
    ["Loans (AUM)", "5,724", "7,349", "9,134", "7,901", "10,547"],
    ["Disbursements", "3,702", "3,933", "4,580", "1,833", "2,933"],
    ["Profit after tax", "245", "295", "330", "129", "209"],
    ["Yield", "22.70%", "22.08%", "21.22%", "21.54%", "20.89%"],
    ["Cost of borrowing", "9.90%", "9.94%", "9.21%", "9.57%", "8.86%"],
    ["Spread", "12.80%", "12.14%", "12.01%", "11.97%", "12.03%"],
    ["NIM", "15.83%", "14.72%", "14.06%", "14.23%", "13.72%"],
    ["Opex / AUM", "8.67%", "7.94%", "7.78%", "8.02%", "7.88%"],
    ["Cost to total income", "35.18%", "33.26%", "33.92%", "34.87%", "35.26%"],
    ["Credit cost", "1.99%", "2.63%", "2.58%", "3.17%", "1.59%"],
    ["Return on net worth", "12.27%", "11.52%", "11.25%", "4.54%*", "6.48%*"],
    ["EPS (Rs)", "19.04", "22.44", "25.17", "9.85*", "15.93*"],
    ["Net asset value per share (Rs)", "182.68", "212.00", "238.24", "222.51", "254.16"],
], first=2.3)
note("As reported in the RHP. *Not annualised.")
para("AUM growth has been steady but profit growth lagged it in FY25 and FY26: PAT rose 20% and 12% against AUM "
     "growth of 28% and 24%. Two things held it back: NIM compressed by about 180 bp over two years as the mix moved "
     "to lower-yield products, and credit cost rose from 2.0% to 2.6%. H1FY27 reversed the second of these, with "
     "credit cost at 1.6% against 3.2% a year earlier. The half also had recoveries of Rs 15 cr and no assignment "
     "gain (Rs 23 cr in FY26). Operating cost remains heavy at about 7.9% of AUM, reflecting small tickets, a large "
     "field force and employee attrition of 58-64%.")

head("ASSET QUALITY")
table([
    ["Metric", "FY24", "FY25", "FY26", "Sep-25", "Sep-26"],
    ["Gross Stage 3", "1.79%", "2.21%", "2.48%", "2.94%", "2.34%"],
    ["Net Stage 3", "0.85%", "1.10%", "1.38%", "1.61%", "1.25%"],
    ["Stage 3 provision coverage", "53.14%", "50.52%", "44.85%", "45.87%", "47.21%"],
    ["30+ days past due", "3.05%", "3.86%", "3.97%", "5.01%", "3.86%"],
    ["Collection efficiency", "96.93%", "95.67%", "95.00%", "94.42%", "96.22%"],
], first=2.3)
para("Stress peaked around September 2025 and has eased since, helped by the unsecured working capital book, where "
     "gross Stage 3 fell from 11.23% to 1.10% in a year. The core secured book has not improved to the same degree: "
     "gross Stage 3 in rural business and home construction loans was 3.21% in September 2026 against 2.09% in FY24. "
     "Net write-offs were also high in FY26 (Rs 168 cr), so the fall in Stage 3 should be read with that in mind. We "
     "assume gross Stage 3 holds near 2.4-2.5% and credit cost of 1.8-1.9% over FY27E-29E.")

# ---------------- risks ----------------
head("KEY RISKS")
bullet("Borrower segment", "Self-employed rural borrowers with limited credit history are exposed to local economic, "
       "climate and political shocks, and to over-borrowing.")
bullet("Geographic concentration", "Four southern states hold about 87% of AUM; Tamil Nadu alone is 42%.")
bullet("Core book delinquency", "Stage 3 in the largest product remains well above its FY24 level.")
bullet("Seasoning of newer products", "Affordable home and used vehicle loans are a third of AUM and have a short "
       "history; vehicle loans carry a loan-to-value near 78%.")
bullet("Margin pressure", "Mix shift, competition and any rise in rates on floating borrowings could narrow spread.")
bullet("Recovery from collateral", "Self-occupied rural property can be slow and difficult to enforce.")
bullet("People and conduct", "Attrition is high. Pending litigation includes criminal FIRs against employees alleging "
       "abetment of suicide (2022, 2023) and assault during collections (2023).")
bullet("Controls", "Auditors reported modifications for FY25 and FY26 relating to audit trail and backup, and delayed "
       "professional tax deposits.")
bullet("Supply of shares", "Financial investors hold most of the pre-issue equity and there is no identifiable "
       "promoter; sales after lock-in expiry could weigh on the stock.")

# ---------------- offer and valuation ----------------
head("IPO STRUCTURE AND USE OF PROCEEDS")
para("The offer of Rs 1,184 cr at the cap price has a fresh issue of Rs 900 cr and an offer for sale of Rs 284 cr by "
     "existing shareholders. Net proceeds of the fresh issue will augment the capital base for onward lending. There "
     "is no pre-IPO placement. No dividend was paid from FY24 to H1FY27, and we assume none over the forecast period. "
     "Our model takes issue costs of Rs 36 cr to the company (house assumption).")

head("VALUATION")
table([
    ["At cap price of Rs 351", "Pre-issue", "Post-issue"],
    ["Shares outstanding (cr)", "13.13", "15.69"],
    ["Market capitalisation (Rs cr)", "4,608", "5,508"],
    ["Net worth, Sep-26 (Rs cr)", "3,338", "4,238"],
    ["Book value per share (Rs)", "254.16", "270.04"],
    ["P/BV on Sep-26 book (x)", "1.38", "1.30"],
    ["P/ABV on Sep-26 book (x)", "1.43", "1.34"],
    ["P/E on FY26 earnings (x)", "13.9", "16.7"],
], first=3.1)
note("Post-issue net worth adds the Rs 900 cr fresh issue before issue costs.")

pat, bv, abv = row("PL", "Profit after tax"), row("Ratios", "Book value per share (Rs)"), \
    row("Ratios", "Adjusted book value per share (Rs)")
roa = row("Ratios", "Return on average assets (RoA)")
roe = row("Ratios", "Return on average equity (RoE)")
aum = [v / 10 for v in row("Ratios", "Gross AUM")]
table([
    ["House estimates (Rs cr)", "FY26A", "FY27E", "FY28E", "FY29E"],
    ["Gross AUM"] + [fmt(v, "n") for v in aum[2:]],
    ["Profit after tax"] + [fmt(v, "n") for v in pat[2:]],
    ["RoA"] + [fmt(v, "p") for v in roa[2:]],
    ["RoE"] + [fmt(v, "p") for v in roe[2:]],
    ["P/BV at Rs 351 (x)"] + [fmt(351 / v, "d") for v in bv[2:]],
    ["P/ABV at Rs 351 (x)"] + [fmt(351 / v, "d") for v in abv[2:]],
    ["P/E at Rs 351, post-issue shares (x)"] + [fmt(5508.1 / v, "d") for v in pat[2:]],
], first=3.1)
note("FY26A multiples are on the FY26 book and post-issue market cap; FY26A book value excludes the fresh issue.")

head("PEER COMPARISON")
table([
    ["Company (FY26)", "Mcap (Rs cr)", "AUM (Rs cr)", "GNPA", "NIM", "Opex/ AUM", "Credit cost", "CRAR", "RoE",
     "P/BV (x)", "P/E (x)"],
    ["Veritas (at cap)", "5,508", "9,134", "2.48%", "14.06%", "7.78%", "2.58%", "33.19%", "11.25%", "1.30", "16.7"],
    ["Five-Star Business", "11,649", "13,225", "3.37%", "18.13%", "6.55%", "1.71%", "51.89%", "16.09%", "1.58",
     "10.6"],
    ["SBFC Finance", "9,406", "11,270", "2.61%", "10.01%", "4.17%", "1.26%", "32.84%", "13.09%", "2.52", "20.7"],
    ["Aavas Financiers", "8,754", "23,452", "1.05%", "4.95%", "3.31%", "0.16%", "44.56%", "13.96%", "1.73", "13.4"],
    ["Aptus Value Housing", "9,226", "9,306", "1.29%", "10.27%", "2.45%", "0.56%", "71.00%", "17.32%", "1.82",
     "9.8"],
    ["Sundaram Finance", "48,051", "79,817", "1.44%", "4.13%", "2.46%", "0.74%", "18.95%", "n.a.", "3.23", "23.2"],
], first=1.3, size=7.5)
note("Peers as disclosed in the RHP; market prices of 30-Nov-2026. Veritas P/BV is on post-issue Sep-26 book. The RHP "
     "peer average P/BV is 2.18x, lifted by Sundaram Finance, which is a much larger and different business.")

head("VALUATION AND RATING: UNRATED")
para("At the cap price Veritas is offered at 1.30x post-issue September 2026 book, below each of the five listed "
     "peers named in the RHP, and at 1.14x FY28E adjusted book on our estimates. The discount to the closest "
     "comparable, Five-Star Business Finance (1.58x), reflects a weaker return profile: RoE of 11% against 16%, "
     "higher operating cost and higher credit cost. The fresh capital keeps leverage low and holds our RoE near 12% "
     "through FY29E, although RoA of about 3.5-3.7% is healthy.")
para("The price therefore looks reasonable and not demanding, with upside depending on credit cost staying below 2% "
     "and operating cost falling as branches and newer products scale. The cap price is also 45% below the Rs 643.71 "
     "per share at which director-nominating shareholders last traded in July 2024. On FY28E, a 25 bp change in "
     "yield, credit cost or opex moves PAT by about Rs 25 cr (4.5%), and the same change in cost of borrowing by "
     "about Rs 19 cr. We do not assign a rating or a target price.")

head("KEY MONITORABLES")
for lead, text in (
    ("Credit cost", "whether the H1FY27 level of 1.6% holds through the second half and FY28."),
    ("Core book Stage 3", "movement from 3.21% in rural business and home construction loans."),
    ("Spread", "effect of the shift to home and vehicle loans against the fall in borrowing cost."),
    ("Operating leverage", "opex/AUM, employee attrition and productivity of newer branches."),
    ("Deployment of capital", "AUM growth and the pace at which RoE recovers after the issue."),
):
    bullet(lead, text)

# ---------------- house format ----------------
head("FINANCIALS - HOUSE NBFC FORMAT")


def block(title, spec):
    rows = [["Rs Mn" if title in ("Profit and Loss", "Balance Sheet") else "Metric"] + YEARS]
    for label, tab, key, kind, scale in spec:
        vals = row(tab, key)
        rows.append([label] + [fmt(v * scale if isinstance(v, (int, float)) else v, kind) for v in vals])
    table(rows, first=2.5, size=8, title=title)


block("Profit and Loss", [(a, "Ratios", a, "n", 1) for a in (
    "Interest income", "Finance costs", "Net interest income", "Net total income", "Operating expenses", "PPOP",
    "Impairment", "Profit before tax", "Profit after tax")])
block("Balance Sheet", [(a, "Ratios", a, "n", 1) for a in (
    "Net worth", "Borrowings", "Net loans", "Gross AUM", "Total assets")])


def growth_rows():
    rows = [["Metric"] + YEARS]
    r = wb["Ratios"]
    start = next(i for i, x in enumerate(r.iter_rows(values_only=True), 1) if x[0] == "Growth (YoY)")
    for i in range(start + 1, start + 8):
        rows.append([r.cell(i, 1).value] + [fmt(r.cell(i, j).value, "p") for j in range(2, 8)])
    return rows


table(growth_rows(), first=2.5, size=8, title="Growth Matrix")
block("Asset Quality", [
    ("Gross Stage 3", "Asset Quality", "Gross Stage 3 (GNPA) %", "p", 1),
    ("Net Stage 3", "Asset Quality", "Net Stage 3 (NNPA) %", "p", 1),
    ("Stage 2", "Asset Quality", "Stage 2 %", "p", 1),
    ("Provision coverage (Stage 3)", "Asset Quality", "Stage 3 provision coverage (PCR)", "p", 1),
    ("Credit cost / avg AUM", "Asset Quality", "Credit cost / average gross AUM", "p", 1),
])
block("Yields, Costs and Margins", [
    ("Yield on avg AUM", "Ratios", "Yield on average gross AUM", "p", 1),
    ("Cost of borrowings", "Ratios", "Cost of borrowings", "p", 1),
    ("Spread", "Ratios", "Spread", "p", 1),
    ("NIM (on avg AUM)", "Ratios", "NIM (NII / average gross AUM)", "p", 1),
])
block("Other Operating Indicators", [
    ("Cost to net total income", "Ratios", "Cost to net total income", "p", 1),
    ("Opex / avg AUM", "Ratios", "Opex / average gross AUM", "p", 1),
    ("Debt / equity (x)", "Capital Adequacy", "Debt / equity (x)", "x", 1),
])
block("Capital Adequacy", [
    ("CRAR (all Tier I)", "Capital Adequacy", "CRAR %", "p", 1),
    ("Total assets / net worth", "Capital Adequacy", "Total assets / net worth (x)", "x", 1),
])
vt = [["Metric"] + YEARS]
for label, vals in (("EPS (Rs)", row("Ratios", "EPS (Rs)")), ("Book value per share (Rs)", bv),
                    ("Adjusted BVPS (Rs)", abv)):
    vt.append([label] + [fmt(v, "d") for v in vals])
vt.append(["P/BV at Rs 351 (x)"] + [fmt(351 / v, "d") for v in bv])
vt.append(["P/ABV at Rs 351 (x)"] + [fmt(351 / v, "d") for v in abv])
vt.append(["P/E at Rs 351 (x)"] + [fmt(5508.1 / v, "d") for v in pat])
table(vt, first=2.5, size=8, title="Valuation Table")
note("P/E uses the post-issue market cap of Rs 5,508 cr; P/BV and P/ABV use per-share book of each year.")
dp = [["Metric"] + YEARS]
for label, key, nth, kind in (
    ("Net interest income", "Net interest income", 3, "p"),
    ("Other net income", "Other net income", 1, "p"),
    ("less: Operating expenses", "less: Operating expenses", 1, "p"),
    ("less: Credit cost", "less: Credit cost", 1, "p"),
    ("less: Tax", "less: Tax", 1, "p"),
    ("RoA", "Return on average assets (RoA)", 1, "p"),
    ("Leverage (x)", "Leverage (average assets / average net worth)", 1, "x"),
    ("RoE", "Return on average equity (RoE)", 1, "p"),
):
    dp.append([label] + [fmt(v, kind) for v in row("Ratios", key, nth)])
table(dp, first=2.5, size=8, title="DuPont (% of average total assets)")

head("DISCLAIMER")
para("This note is prepared for internal research use from the Red Herring Prospectus of Veritas Finance Limited dated "
     "December 3, 2026, the price band advertisement and house estimates. It is not investment advice and does not "
     "constitute an offer or solicitation to buy or sell any security. Peer figures are as disclosed in the RHP and "
     "have not been independently verified against those companies' filings. Investors should read the full Red "
     "Herring Prospectus, including the complete Risk Factors section, before making an investment decision.", 8)

doc.save(OUT)
print(OUT)
