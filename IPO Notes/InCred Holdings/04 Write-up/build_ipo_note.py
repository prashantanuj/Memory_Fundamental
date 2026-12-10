"""Build the InCred Holdings IPO note. Forecast tables are read from the model workbook."""
import os
import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
MODEL = os.path.join(HERE, "..", "03 Model", "InCred Holdings - Financial Model.xlsx")
OUT = os.path.join(HERE, "InCred Holdings IPO Note 10-12-2026.docx")
NAVY = RGBColor(0x1F, 0x38, 0x64)
MCAP = 9473.8  # post-issue market cap at cap price, Rs crore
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
for j, (txt, al) in enumerate((("IPO NOTE", 0), ("UNRATED", 1), ("10th December 2026", 2))):
    c = t.cell(0, j)
    shade(c, "E2EFDA" if j == 1 else "DCE6F1")
    c.paragraphs[0].alignment = al
    c.paragraphs[0].paragraph_format.space_after = Pt(0)
    run(c.paragraphs[0], txt, 9, True, NAVY)
widths(t, [WIDTH / 3] * 3)

p = para(justify=False, after=0)
p.paragraph_format.space_before = Pt(4)
run(p, "InCred Holdings Limited", 14, True, NAVY)
para("Diversified retail lender | Price Band: Rs 123-130/share | Issue Open: 9th to 11th December 2026", 9, justify=False)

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
    ("Price band", "Rs 123-130"),
    ("Face value", "Rs 10"),
    ("Lot size", "115 shares (Rs 14,950 at cap)"),
    ("Anchor bidding", "8-Dec-2026"),
    ("Issue period", "9 to 11-Dec-2026"),
    ("Listing", "BSE and NSE, ~16-Dec-2026"),
    ("Issue size", "Rs 1,454-1,494 cr"),
    ("Fresh issue", "Rs 750 cr"),
    ("Offer for sale", "5.72 cr shares (Rs 704-744 cr)"),
    ("Post-issue shares", "73.20-72.88 cr"),
    ("Post-issue market cap", "Rs 9,004-9,474 cr"),
    ("Book running lead managers", "IIFL Capital, Kotak Mahindra Capital, Nomura, UBS, InCred Capital (marketing only)"),
    ("Registrar", "MUFG Intime India"),
    ("Credit rating (lending arm)", "CRISIL AA- and ICRA AA- (Stable)"),
):
    cell_line(left, k + ": ", v)

cell_line(right, "BUSINESS OVERVIEW", "", 9, first=True)
for text in (
    "InCred Holdings is the listed-to-be parent of InCred Financial Services (IFSL), a non-deposit-taking NBFC, which "
    "is its wholly owned lending subsidiary. The group was founded by Bhupinder Singh and lends across personal loans, "
    "student (education) loans for study abroad, secured business loans (loan against property and school finance), "
    "specialised MSME loans and loans to other financial institutions.",
    "As of 30-Sep-2026 assets under management (AUM) were Rs 18,099 cr, served through 178 branches with 3,429 "
    "employees and 6.22 lakh active customers. AUM grew at a 32.6% CAGR over FY24-26 and 31.1% year on year to "
    "September 2026. Personal loans are 58% and student loans 18% of AUM.",
    "FY26 PAT was Rs 416 cr (RoE 10.2%); H1FY27 PAT was Rs 320 cr, up 65% year on year, with annualised RoE of "
    "14.2%. Capital adequacy of the lending arm was 24.0%, all Tier I, before the fresh issue.",
):
    cell_line(right, "", text, 8.5, justify=True)
note("Source: RHP dated 2-Dec-2026 and our estimates. The price band advertisement was not obtained: price band, lot "
     "size and listing date are from press reports. Share count and market cap are shown at floor and cap price.")

# ---------------- ownership and management ----------------
head("SHAREHOLDING PATTERN")
table([
    ["Shareholder", "Pre-Offer %", "Post-Offer % (at cap)"],
    ["B Singh Holdings (promoter)", "15.90", "14.65"],
    ["KKR India Financial Investments (selling)", "13.03", "6.51"],
    ["MNI Ventures", "8.64", "7.95"],
    ["NAAB Securities (promoter group)", "3.86", "3.56"],
    ["V'Ocean Investments", "2.90", "2.67"],
    ["Moore Strategic Ventures (selling)", "1.89", "0.00"],
    ["Elevar", "1.57", "1.45"],
    ["MEMG Family Office", "1.52", "1.40"],
    ["Zerodha Broking", "1.45", "1.33"],
    ["Kamath Associates", "1.45", "1.33"],
    ["Ravindran Pillai Balakrishna Pillai", "1.20", "1.10"],
    ["Geetika Jain", "1.15", "1.06"],
    ["Bhupinder Singh and rest of promoter group", "1.28", "1.18"],
    ["Others, including new public shareholders", "44.15", "55.80"],
], first=4.3)
note("Pre-offer on 67.11 cr shares; post-offer on 72.88 cr shares, assuming all offered shares are sold. Promoter and "
     "promoter group hold 21.05% pre-offer and about 19.4% after; they do not sell in the offer.")

head("BOARD OF DIRECTORS AND KEY MANAGERIAL PERSONNEL")
table([
    ["Name", "Designation"],
    ["Bhupinder Singh", "Chairman, Whole-Time Director & CEO; founder (earlier Deutsche Bank, co-head corporate banking and securities, Asia Pacific)"],
    ["Gaurav Maheshwari", "Whole-Time Director and CFO (earlier CFO, Standard Chartered Bank India)"],
    ["Vivekanand P S", "Non-Executive Director (nominee of OAKS Asset Management)"],
    ["Rupa Rajul Vora", "Independent Director (earlier group CFO, IDFC Alternatives)"],
    ["Karnam Sekar", "Independent Director (career banker)"],
    ["Saurabh Kant Singh", "Independent Director (from Aug-2025)"],
    ["Ambika Bisla", "Independent Director (from Oct-2025)"],
    ["Nikita Deepak Shetty", "Company Secretary and Compliance Officer"],
    ["Prithviraj Chandrasekhar", "Head, Consumer Finance (IFSL)"],
    ["Saurabh Jhalaria", "Head, Education and MSME lending (IFSL)"],
    ["Mallika Mittal", "Chief Risk Officer (IFSL, from Apr-2025)"],
], first=2.2, left=True)

# ---------------- industry ----------------
head("INDUSTRY OVERVIEW")
para("Per the industry report in the RHP, systemic credit is projected to grow at a 13-14% CAGR over FY27-29 and the "
     "retail credit market at 14-16%, from about Rs 111 tn in March 2027 to Rs 145-150 tn in March 2029. InCred's "
     "segments are projected to grow faster than the system: personal loans at 16-18% (FY26-29), MSME credit at "
     "21-22% and loans against property at 19-21%. Education loans outstanding rose from Rs 938 bn in FY20 to Rs "
     "2,165 bn in FY25.")
para("Growth in unsecured retail credit has drawn many lenders, including banks with a lower cost of funds, large "
     "NBFCs and digital platforms. The segment is also where regulatory tightening and credit-cycle stress tend to "
     "show first.")

# ---------------- strengths ----------------
head("KEY STRENGTHS")
bullet("Fast, broad-based growth", "AUM doubled from Rs 9,039 cr in FY24 to Rs 18,099 cr in September 2026 across "
       "five product lines; the industry report ranks it the second fastest-growing diversified NBFC on AUM and PAT "
       "CAGR over FY24-26.")
bullet("Asset quality held through the growth", "Gross Stage 3 has stayed at 1.9-2.2% and net Stage 3 below 0.9% "
       "since FY24, with provision coverage of 67% in September 2026.")
bullet("Prime-leaning personal loan book", "95% of H1FY27 personal loan disbursements were to salaried borrowers and "
       "79% to customers with bureau scores above 730. Static-pool delinquency in the industry report is below the "
       "NBFC average.")
bullet("Student loan franchise", "Two co-borrowers are required; there were 35 non-performing accounts among 9,674 "
       "borrowers in September 2026 (gross Stage 3 of 0.28%).")
bullet("Diversified funding and rating", "55 lenders, CRISIL and ICRA AA- (Stable), and cost of borrowing down from "
       "10.42% in FY24 to 9.41% in H1FY27.")
bullet("Capital and liquidity", "CRAR of 24.0% before the issue, LCR of 199% and no negative cumulative "
       "asset-liability gap in any bucket.")

# ---------------- business model ----------------
head("BUSINESS MIX AND DISTRIBUTION")
table([
    ["Product", "AUM, Sep-26 (Rs cr)", "Share of AUM", "Avg ticket, FY26 (Rs lakh)", "Portfolio yield, FY26", "Gross Stage 3, Sep-26"],
    ["Personal loans", "10,417", "57.6%", "2.2", "22.05%", "2.35%"],
    ["Student loans", "3,323", "18.4%", "34.1", "12.98%", "0.28%"],
    ["Secured business loans", "2,073", "11.5%", "19.0", "15.18%", "1.54%"],
    ["Specialised MSME loans", "1,373", "7.6%", "18.5", "14.97%", "2.43%"],
    ["Loans to financial institutions", "751", "4.1%", "907", "11.42%", "1.20%"],
    ["Others", "163", "0.9%", "-", "-", "-"],
], first=2.1)
para("The mix has moved sharply towards personal loans, from 43% of AUM in FY24 to 58% in September 2026, while "
     "specialised MSME fell from 12% to 8% and a discontinued wholesale book ran off. Personal loans carry the highest "
     "yield, so the shift helps margin but also raises unsecured exposure: personal and student loans together are 76% "
     "of AUM.")
para("Student lending has slowed. Disbursements fell 48% in FY26 to Rs 530 cr as lending for US courses dropped: the "
     "US was 82% of student loan disbursements in FY24 and 12% in H1FY27, with the UK and Ireland now the largest "
     "destination at 55%. Secured business loans are the fastest-growing line (disbursements up 115% in H1FY27). About "
     "38% of AUM is sourced through partners and other third parties. On-book loans are 91% of AUM; the balance is "
     "assigned or co-lent.")

# ---------------- financials ----------------
head("FINANCIAL PERFORMANCE")
table([
    ["Metric (Rs cr)", "FY24", "FY25", "FY26", "H1FY26", "H1FY27"],
    ["AUM", "9,039", "12,585", "15,881", "13,803", "18,099"],
    ["Disbursements", "6,713", "8,299", "9,954", "4,207", "6,222"],
    ["Net interest income", "740", "1,065", "1,410", "650", "860"],
    ["Profit after tax", "309", "373", "416", "194", "320"],
    ["Portfolio yield", "17.74%", "17.92%", "18.06%", "18.30%", "18.75%"],
    ["Cost of borrowing", "10.42%", "10.08%", "9.90%", "10.20%", "9.41%"],
    ["NIM (on average AUM)", "9.80%", "9.85%", "9.91%", "9.85%", "10.12%"],
    ["Opex / average AUM", "5.35%", "5.29%", "5.43%", "5.59%", "5.46%"],
    ["Credit cost", "-0.25%", "1.74%", "2.14%", "2.30%", "1.71%"],
    ["Return on average AUM", "4.09%", "3.45%", "2.92%", "2.94%", "3.77%"],
    ["Return on equity", "10.41%", "10.38%", "10.20%", "9.80%", "14.16%"],
    ["EPS (Rs)", "5.07", "5.81", "6.37", "2.98*", "4.91*"],
    ["Net asset value per share (Rs)", "52.77", "58.74", "66.30", "62.61", "71.60"],
], first=2.3)
note("As reported in the RHP; half-year ratios are annualised. *Not annualised.")
para("Profit growth lagged loan growth until this year. PAT rose 21% in FY25 and 11% in FY26 while AUM grew 39% and "
     "26%. The main reason was credit cost: FY24 had a net write-back of Rs 19 cr on recoveries from the old wholesale "
     "book, against charges of Rs 188 cr in FY25 and Rs 305 cr in FY26. The tax rate also rose from 23% to 27%.")
para("H1FY27 was much stronger, with PAT up 65%. NII grew 32%, fee income rose 56% and cost of borrowing fell 79 bp. "
     "Part of the improvement in credit cost is from recoveries on the legacy book: excluding it, credit cost was "
     "2.24% against the reported 1.71%, compared with 2.21% in FY26. Reported PAT should therefore not be read as the "
     "run-rate without that adjustment.")
para("FY24-26 profit was also helped by low cash tax as past losses were used: the deferred tax asset fell from Rs "
     "395 cr in FY24 to Rs 130 cr in September 2026.")

head("ASSET QUALITY AND FUNDING")
table([
    ["Metric", "FY24", "FY25", "FY26", "Sep-25", "Sep-26"],
    ["Gross Stage 3", "2.14%", "1.94%", "2.10%", "2.17%", "1.93%"],
    ["Net Stage 3", "0.85%", "0.73%", "0.77%", "0.82%", "0.64%"],
    ["Stage 3 provision coverage", "60.71%", "63.02%", "63.75%", "62.85%", "67.43%"],
    ["Stage 2 share", "1.72%", "1.46%", "1.08%", "1.39%", "1.18%"],
    ["Personal loans, gross Stage 3", "3.35%", "2.82%", "2.59%", "2.88%", "2.35%"],
    ["Collection efficiency", "97.18%", "97.88%", "98.46%", "98.21%", "98.66%"],
    ["Total borrowings (Rs cr)", "5,017", "8,359", "10,968", "9,202", "14,115"],
    ["Securitisation share of borrowings", "0.66%", "6.26%", "13.12%", "8.05%", "19.97%"],
    ["Debt / equity (x)", "1.48", "2.20", "2.52", "2.24", "3.00"],
    ["CRAR (lending subsidiary)", "30.44%", "25.73%", "24.90%", "25.29%", "23.99%"],
], first=2.6)
para("Headline ratios are healthy and improving, but they are flattered by growth: personal loan disbursements in the 12 "
     "months to September 2026 were Rs 7,744 cr against a book of Rs 10,417 cr, so much of it is unseasoned. Write-offs were Rs 137 cr in FY26 and Rs 82 cr in H1FY27. Securitisation has "
     "become a material funding source, at a fifth of borrowings against under 1% in FY24. Leverage has doubled over "
     "the same period, which is why the fresh issue matters. We assume gross Stage 3 of 2.05-2.20% and credit cost of "
     "1.9-2.2% over FY27E-29E.")

# ---------------- risks ----------------
head("KEY RISKS")
bullet("Unsecured concentration", "Personal loans are 58% of AUM. A turn in the retail credit cycle or tighter RBI "
       "risk weights would hit growth, credit cost and capital together.")
bullet("Student loan exposure", "Disbursements for US courses have fallen sharply and visa or immigration changes "
       "abroad can hit demand and repayment; the book has a tenor of about 15 years and much of it is still in or just out of moratorium.")
bullet("Legacy wholesale matter", "SFIO sought information and the Enforcement Directorate searched the lending arm's "
       "office (June 2024) and summoned the promoter-CEO (May 2025) in connection with loans to Amtek Auto. The RHP "
       "states there has been no further communication.")
bullet("Complaints around the offer", "The RHP lists a long series of complaints, largely from one individual, about "
       "a legacy wholesale exposure and its sale, which the company disputes.")
bullet("Regulatory observations", "RBI's FY25 inspection revised reported gross NPA from 1.94% to 2.08% and CRAR "
       "from 26.11% to 25.73%; a show cause notice of July 2026 was closed. The FY26 inspection report is awaited.")
bullet("Funding", "The company has no deposits and relies on bank loans, debentures and securitisation; operating "
       "cash flow is negative as the book grows.")
bullet("Partner sourcing", "About 38% of AUM comes through third parties, which adds conduct and concentration risk.")
bullet("Competition and margin", "Banks and larger NBFCs borrow more cheaply; InCred's cost of borrowing of 9.4% is "
       "above all the large peers named in the RHP.")
bullet("Supply of shares", "Promoters hold only about 19% after the issue and the rest is widely held by financial and "
       "individual investors, so sales after lock-in expiry could weigh on the stock.")

# ---------------- offer and valuation ----------------
head("IPO STRUCTURE AND USE OF PROCEEDS")
para("The offer of Rs 1,494 cr at the cap price has a fresh issue of Rs 750 cr and an offer for sale of 5.72 cr shares "
     "(Rs 744 cr). KKR is selling 4.0 cr shares and Moore Strategic Ventures 1.27 cr. KKR's stated cost of acquisition "
     "is Rs 159.98 a share, above the cap price. The net fresh proceeds will be invested in IFSL to add Tier I capital "
     "for onward lending. Up to Rs 10 cr is reserved for employees. No dividend has been declared in FY24-H1FY27 and we "
     "assume none over the forecast period. Offer expenses are not yet disclosed; we assume Rs 30 cr to the company.")
para("InCred Capital Financial Services, a group company of the promoters, is named among the book running lead "
     "managers and is restricted to marketing the offer.")

head("VALUATION")
table([
    ["At cap price of Rs 130", "Pre-issue", "Post-issue"],
    ["Shares outstanding (cr)", "67.11", "72.88"],
    ["Market capitalisation (Rs cr)", "8,724", "9,474"],
    ["Net worth, Sep-26 (Rs cr)", "4,706", "5,456"],
    ["Book value per share (Rs)", "71.60", "74.87"],
    ["P/BV on Sep-26 book (x)", "1.82", "1.74"],
    ["P/ABV on Sep-26 book (x)", "1.86", "1.77"],
    ["P/E on FY26 earnings (x)", "20.9", "22.8"],
], first=3.1)
note("Post-issue net worth adds the Rs 750 cr fresh issue before issue costs. Pre-issue book value per share is the "
     "RHP figure; adjusted book deducts net Stage 3 loans.")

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
    ["P/BV at Rs 130 (x)"] + [fmt(130 / v, "d") for v in bv[2:]],
    ["P/ABV at Rs 130 (x)"] + [fmt(130 / v, "d") for v in abv[2:]],
    ["P/E at Rs 130, post-issue shares (x)"] + [fmt(MCAP / v, "d") for v in pat[2:]],
], first=3.1)
note("FY26A multiples are on the FY26 book and post-issue market cap; FY26A book value excludes the fresh issue.")

head("PEER COMPARISON")
table([
    ["Company (FY26)", "AUM (Rs cr)", "GNPA", "NIM", "Opex/ AUM", "Credit cost", "CRAR", "RoE",
     "P/BV (x)", "P/E (x)"],
    ["InCred (at cap)", "15,881", "2.10%", "9.91%", "5.43%", "2.14%", "24.90%", "10.20%", "1.74", "22.8"],
    ["Bajaj Finance", "3,72,986", "1.27%", "11.72%", "4.88%", "2.73%", "21.55%", "18.76%", "6.07", "37.1"],
    ["HDB Financial", "1,18,733", "2.44%", "7.96%", "3.79%", "2.49%", "21.40%", "13.94%", "2.25", "18.1"],
    ["Aditya Birla Capital", "1,59,916", "1.33%", "6.06%", "1.93%", "1.18%", "16.79%", "15.10%", "3.06", "29.6"],
    ["Poonawalla Fincorp", "60,348", "1.44%", "8.65%", "4.59%", "2.30%", "16.83%", "5.91%", "4.17", "75.3"],
    ["SBI Cards", "30,740", "2.41%", "11.20%", "14.60%", "8.60%", "25.50%", "14.60%", "3.57", "25.9"],
    ["Five-Star Business", "13,225", "3.37%", "19.86%", "6.60%", "1.72%", "51.89%", "16.06%", "1.72", "11.4"],
    ["SBFC Finance", "11,270", "2.61%", "10.33%", "4.19%", "1.27%", "32.84%", "14.18%", "2.61", "20.8"],
], first=1.3, size=7.5)
note("Peers as disclosed in the RHP; peer prices of 25-Nov-2026; definitions differ by company. Aditya Birla Capital "
     "operating ratios are for its NBFC business. InCred P/BV is on post-issue Sep-26 book. The RHP peer average P/BV "
     "is 3.35x, lifted by Bajaj Finance.")

head("VALUATION AND RATING: UNRATED")
sens = [wb["IPO Valuation"].cell(r, 2).value for r in range(1, wb["IPO Valuation"].max_row + 1)
        if wb["IPO Valuation"].cell(r, 1).value in ("Booked loan yield +25 bp", "Cost of borrowings +25 bp")]
para(f"At the cap price InCred is offered at 1.74x post-issue September 2026 book, and at {130 / abv[4]:.2f}x FY28E "
     "adjusted book on our estimates. This is below the large diversified peers named in the RHP (2.25-6.07x) and "
     "close to Five-Star Business Finance (1.72x). The discount is explained by returns: FY26 RoE of 10.2% was among "
     "the lowest in the group, against 14-19% for most peers.")
para(f"The case rests on RoE improving from here. H1FY27 annualised RoE was 14.2% and we estimate {roe[3] * 100:.1f}% "
     f"in FY27E and {roe[5] * 100:.1f}% by FY29E, helped by operating leverage and a lower cost of borrowing. If that "
     "is delivered, the price leaves room; if credit cost on the young personal loan book rises, it does not. On "
     f"FY28E, a 25 bp change in booked yield, credit cost or opex moves PAT by about Rs {sens[0]:.0f} cr, and the same "
     f"change in cost of borrowing by about Rs {abs(sens[1]):.0f} cr. We do not assign a rating or a target price.")

head("KEY MONITORABLES")
for lead, text in (
    ("Credit cost", "especially excluding legacy recoveries, and early delinquency in personal loans."),
    ("RoE", "whether the H1FY27 level of 14% holds after the fresh capital."),
    ("Student loans", "disbursement recovery and delinquency as moratoriums end."),
    ("Funding", "cost of borrowing, reliance on securitisation and rating movement."),
    ("Regulatory and legal", "RBI's FY26 inspection report and any follow-up in the Amtek Auto matter."),
):
    bullet(lead, text)

# ---------------- financials ----------------
head("FINANCIALS")


SHORT = {
    "Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares": "Adjusted BVPS (Rs)",
    "Yield on Advances (% , loan interest / average net advances)": "Yield on advances",
    "Cost of Funds (%, finance cost ex lease / average borrowings)": "Cost of funds",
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
            out.append(c.value if isinstance(c.value, str) else fmt(c.value, kind))
        blocks[-1][1].append([SHORT.get(label, label)] + out)
    return blocks


for title, rows in ratio_blocks():
    rows[0][0] = "Rs Mn" if "(Rs Mn)" in title else "Metric"
    table(rows, first=2.5, size=8, title=title)
note("FY24A averages need the FY23 balance sheet, which is not in the model; those cells are blank. P/BV and P/ABV "
     "are at Rs 130 on each year's book; FY24A-26A are pre-issue.")

head("DISCLAIMER")
para("This note on InCred Holdings Limited is prepared for internal research use from the Red Herring Prospectus dated "
     "December 2, 2026 and our estimates; price band, lot size and listing date are from press reports. It is not "
     "investment advice and does not constitute an offer or solicitation to buy or sell any security. Forecasts rest on "
     "our assumptions, as the company gives no guidance, and actual results may differ materially. Peer and industry "
     "figures are as disclosed in the RHP and have not been independently verified. Investors should read the full Red "
     "Herring Prospectus, including the complete Risk Factors section, before making an investment decision.", 8)

doc.save(OUT)
print(OUT)
