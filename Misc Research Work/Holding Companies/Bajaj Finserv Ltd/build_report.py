import openpyxl, os
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

D = r"D:\AI Work\Misc Research Work\Holding Companies\Bajaj Finserv Ltd"
wb = openpyxl.load_workbook(os.path.join(D, "Bajaj Finserv - Holdco Model.xlsx"), data_only=True)
S, LT, BF, GI, LI, P, I, Q = (wb[n] for n in ["SOTP", "Look-through", "Bajaj Finance", "Bajaj General", "Bajaj Life", "Parent", "Inputs", "Q2FY27 Actuals"])
v = lambda ws, a: ws[a].value
NAVY = "#1F3864"; TEAL = "#2E75B6"; GREY = "#7F7F7F"; AMB = "#C55A11"; GRN = "#548235"

# ---------- charts
fig, ax = plt.subplots(figsize=(7.2, 3.3), dpi=200)
labs = ["BFS market\ncap", "Bajaj Finance stake\nat its CMP", "NAV (stake at CMP,\nothers at base)", "NAV (base multiples)", "Fair value\n(25% discount)"]
mc = v(S, "B40"); stk = v(S, "B41"); nav_m = v(S, "E30"); nav_b = v(S, "C30"); fvm = v(S, "C33") * v(I, "B6")
vals = [mc, stk, nav_m, nav_b, fvm]
b = ax.bar(labs, [x / 1000 for x in vals], color=[AMB, TEAL, TEAL, NAVY, GRN], width=0.6)
for r, x in zip(b, vals):
    ax.text(r.get_x() + r.get_width() / 2, x / 1000 + 6, f"{x/1000:,.0f}", ha="center", fontsize=8, fontweight="bold")
ax.set_ylabel("Rs '000 Cr", fontsize=8); ax.tick_params(labelsize=7)
for s_ in ("top", "right"): ax.spines[s_].set_visible(False)
ax.set_title("The market values all of BFS at 85% of its Bajaj Finance stake alone", fontsize=9, loc="left", fontweight="bold")
plt.tight_layout(); plt.savefig(os.path.join(D, "chart_nav.png")); plt.close()

yrs = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E"]
c_bf = [v(LT, f"{c}7") for c in "CDEFG"]; c_in = [v(LT, f"{c}11") for c in "CDEFG"]; tot = [v(LT, f"{c}18") for c in "CDEFG"]
fig, ax = plt.subplots(figsize=(7.2, 3.0), dpi=200)
ax.bar(yrs, c_bf, color=NAVY, label="Share of Bajaj Finance profit", width=0.55)
ax.bar(yrs, c_in, bottom=c_bf, color=TEAL, label="Share of insurers' profit (Indian GAAP)", width=0.55)
for i, t in enumerate(tot):
    ax.text(i, c_bf[i] + c_in[i] + 350, f"{t:,.0f}", ha="center", fontsize=8, fontweight="bold")
ax.legend(fontsize=7, frameon=False, loc="upper left"); ax.tick_params(labelsize=7); ax.set_ylabel("Rs Cr", fontsize=8)
for s_ in ("top", "right"): ax.spines[s_].set_visible(False)
ax.set_title("Gross contributions and attributable PAT (label, after parent costs and emerging-business losses)", fontsize=8.5, loc="left", fontweight="bold")
plt.tight_layout(); plt.savefig(os.path.join(D, "chart_pat.png")); plt.close()

# ---------- docx helpers
doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.left_margin = sec.right_margin = Cm(1.8); sec.top_margin = Cm(1.6); sec.bottom_margin = Cm(1.5)
st = doc.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(9.5)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
st.paragraph_format.space_after = Pt(4)

def shade(cell, color):
    tcPr = cell._tc.get_or_add_tcPr(); sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), color); tcPr.append(sh)

def H(text, size=12):
    p = doc.add_paragraph(); r = p.add_run(text); r.bold = True; r.font.size = Pt(size); r.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
    p.paragraph_format.space_before = Pt(8); p.paragraph_format.space_after = Pt(3)
    pPr = p._p.get_or_add_pPr(); bd = OxmlElement("w:pBdr"); bt = OxmlElement("w:bottom")
    for k, val in (("val", "single"), ("sz", "6"), ("space", "1"), ("color", "1F3864")): bt.set(qn("w:" + k), val)
    bd.append(bt); pPr.append(bd)

def Pg(text, bold_lead=None):
    p = doc.add_paragraph(); p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if bold_lead:
        r = p.add_run(bold_lead + " "); r.bold = True
    p.add_run(text); return p

def B(text, lead=None):
    p = doc.add_paragraph(style="List Bullet"); p.paragraph_format.space_after = Pt(2)
    if lead:
        r = p.add_run(lead + " "); r.bold = True
    p.add_run(text)

def T(rows, widths=None, head=True, fs=8, bold_rows=()):
    t = doc.add_table(rows=len(rows), cols=len(rows[0])); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            c = t.cell(i, j); c.text = ""; p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val)); r.font.size = Pt(fs)
            if j > 0: p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            if i == 0 and head:
                r.bold = True; r.font.color.rgb = RGBColor(255, 255, 255); shade(c, "1F3864")
            elif i in bold_rows:
                r.bold = True; shade(c, "D9E2F3")
    if widths:
        for row in t.rows:
            for j, w in enumerate(widths): row.cells[j].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t

def src(text):
    p = doc.add_paragraph(); r = p.add_run(text); r.italic = True; r.font.size = Pt(7.5); r.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

f0 = lambda x: f"{x:,.0f}"; f1 = lambda x: f"{x:,.1f}"; f2 = lambda x: f"{x:,.2f}"; pc = lambda x: f"{x*100:.1f}%"
cmp_h = v(I, "B5"); cmp_c = v(I, "B4")
nav_ps = v(S, "C25"); fv_b, fv_bear, fv_bull = v(S, "C27"), v(S, "B27"), v(S, "D27")
disc_mkt = v(S, "B38"); ups = v(S, "C29")


f0 = lambda x: f"{x:,.0f}"; f1 = lambda x: f"{x:,.1f}"; f2 = lambda x: f"{x:,.2f}"; pc = lambda x: f"{x*100:.1f}%"
cmp_b = v(I, "B5"); cmp_f = v(I, "B4")
nav_ps = v(S, "C31"); fv_b, fv_bear, fv_bull = v(S, "C33"), v(S, "B33"), v(S, "D33")
disc_mkt = v(S, "B44"); ups = v(S, "C35")
nav_tot = v(S, "C30")

p = doc.add_paragraph(); r = p.add_run("Bajaj Finserv Ltd"); r.bold = True; r.font.size = Pt(20); r.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
p = doc.add_paragraph(); r = p.add_run("The market pays less for the whole group than for its Bajaj Finance stake alone"); r.font.size = Pt(12); r.italic = True
p = doc.add_paragraph(); r = p.add_run("Holding company | NSE: BAJAJFINSV | BSE: 532978 | Unregistered core investment company | Prepared 29-Dec-2026 | Not rated"); r.font.size = Pt(8.5); r.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

T([["Key data", "", "", ""],
   ["CMP (11-Dec-2026)", f"Rs {cmp_b:,.0f}", "Market cap", f"Rs {f0(v(S,'B40'))} Cr"],
   ["Base fair value (25% discount)", f"Rs {f0(fv_b)}  ({ups*100:+.0f}%)", "Bear / Bull", f"Rs {f0(fv_bear)} / Rs {f0(fv_bull)}"],
   ["NAV per share (base)", f"Rs {f0(nav_ps)}", "Discount to NAV at market", pc(disc_mkt)],
   ["FY26A / FY28E attributable EPS", f"Rs {f0(v(LT,'C19'))} / Rs {f0(v(LT,'E19'))}", "P/B on look-through BVPS FY27E", f"{f2(v(LT,'D41'))}x"],
   ["Bajaj Finance share of base NAV", pc(v(S,'C9')/nav_tot), "BFS DPS FY26 (final)", f"Rs 1.50 ({v(P,'C25')*100:.2f}% yield)"]], widths=[5.2, 4.3, 4.6, 3.4])

H("1. Investment view")
Pg(f"Bajaj Finserv (BFS) is the holding company of three businesses: a 51.3% stake in Bajaj Finance (listed; Rs {f0(v(S,'B41'))} Cr at market), and 77.33% of each of Bajaj General Insurance and Bajaj Life Insurance (both unlisted, both fully Bajaj-owned since Allianz exited in March 2026). At Rs {cmp_b:,.0f} BFS is worth Rs {f0(v(S,'B40'))} Cr, which is {pc(v(S,'B42'))} of the value of the Bajaj Finance stake alone. The insurers, the asset-management and alternate-investment arms and the parent's cash are therefore valued at less than nothing. H1FY27 profit attributable to BFS shareholders was Rs 5,890 Cr, up 17%, even though the general insurer earned less than a year ago.", "What we think.")
Pg(f"Unlike a pure investment holdco, BFS gets real cash: dividends of Rs 3,404 Cr reached the parent in H1FY27 alone (Bajaj Finance Rs 1,916 Cr, Bajaj General Rs 1,488 Cr). Against that, three things justify a discount: about {pc(v(S,'C9')/nav_tot)} of base NAV is one listed stock, so the market can already see and price it; the group is committing Rs 5,800 Cr to Bajaj Finance warrants, which leaves the parent with little spare liquidity by FY28E; and the emerging businesses lose money (Rs 144 Cr in Q2FY27). Our base case assumes the market discount of {pc(disc_mkt)} narrows to 25%, giving a fair value of Rs {f0(fv_b)} ({ups*100:+.0f}%). The bear case (35% discount, 3.6x P/ABV on Bajaj Finance, insurers at 9x VNB and 3.0x book) is Rs {f0(fv_bear)}, {abs(v(S,'B35'))*100:.0f}% below the current price; the bull case is Rs {f0(fv_bull)}.", "Why the discount exists, and what we assume.")
Pg(f"The upside is not a call on the businesses; it is a call on the discount. If it holds at {pc(disc_mkt)}, shareholders still earn the growth in NAV, which compounds at about {pc(v(S,'F78'))} a year in our base case (FY26A to FY30E) because Bajaj Finance grows adjusted book value per share from Rs 163 to Rs 354. Fair value is our estimate, not a rating.", "How to read this.")
doc.add_picture(os.path.join(D, "chart_nav.png"), width=Cm(16.2))
src("Source: company filings (FY26 annual report, Q2FY27 results), in-house Bajaj Finance model, our estimates. Prices are public quotes from 26-Nov and 11-Dec 2026 and not same-day.")

H("2. What BFS owns")
T([["Holding", "Stake", "Cost (Rs Cr)", "Value at base (Rs Cr)", "How valued"],
   ["Bajaj Finance (listed; holds 86.7% of Bajaj Housing Finance)", "51.3%", "3,099.6", f0(v(S, "C9")), "4.5x P/ABV on Mar-28E ABV (Rs 253), incl. 5.7 Cr warrant shares"],
   ["Bajaj Life Insurance (unlisted)", "77.33%", "515.6", f0(v(S, "C16")), "FY27E embedded value + 13x FY27E VNB"],
   ["Bajaj General Insurance (unlisted)", "77.33%", "617.0", f0(v(S, "C20")), "4.3x P/B on FY27E net worth"],
   ["Emerging businesses (Direct, Health, Asset Mgmt, Ventures, Alternate Inv.)", "80-100%", "3,029.2", f0(v(S, "C25")), "1.0x cost, incl. infusions to FY28E"],
   ["Parent liquid assets and other net assets (Mar-28E)", "-", "-", f0(v(S, "C26")), "After warrants of Rs 5,800 Cr"],
   ["Net asset value", "", "", f0(v(S, "C30")), ""]], widths=[6.2, 1.6, 2.0, 2.8, 5.2], bold_rows=(6,), fs=7.5)
Pg(f"Consolidated profit of Rs 19,669 Cr in FY26 is double what belongs to BFS shareholders (Rs 9,801 Cr): non-controlling interests take 50%, mostly the public holders of Bajaj Finance. We value on the shareholder-attributable numbers, and the cost of each subsidiary is netted out of the parent's own equity so nothing is counted twice. The market's valuation of Bajaj Finance already includes its 86.7% of Bajaj Housing Finance (AUM Rs 1.58 lakh Cr, profit up 18% in Q2FY27), so the housing subsidiary is not valued separately.")

H("3. The parent: a cash machine that keeps spending")
T([["Rs Cr", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E"],
   ["Dividends from subsidiaries"] + [f0(v(P, f"{c}5") + v(P, f"{c}6") + v(P, f"{c}7")) for c in "BCDEFG"],
   ["Interest, other income, net of funding"] + [f0(v(P, f"{c}8") + v(P, f"{c}9")) for c in "BCDEFG"],
   ["Parent PAT"] + [f0(v(P, f"{c}14")) for c in "BCDEFG"],
   ["DPS (Rs, FV Re 1)"] + [f2(v(P, f"{c}20")) for c in "BCDEFG"],
   ["Capital into subsidiaries + warrants"] + ["n.a.", "n.a."] + [f0(v(P, f"{c}27") + v(P, f"{c}28")) for c in "DEFG"],
   ["Liquid assets (year-end)"] + [f0(v(P, f"{c}29")) for c in "BCDEFG"]], widths=[5.2, 2, 2, 2, 2, 2, 2])
src("Source: BFS FY26 annual report (standalone), Q1-Q2FY27 filings; FY27E-30E our estimates. FY26A PAT Rs 1,432 Cr; EPS Rs 8.96.")
Pg(f"About 86% of the parent's income is dividends from subsidiaries, and H1FY27 shows the scale: Rs 3,404 Cr, against Rs 1,788 Cr for the whole of FY26 (the general insurer paid Rs 1,925 Cr in Q1FY27; its Q2 release cites distributions to shareholders of Rs 3,515 Cr). BFS pays out only about 17% of parent profit as dividend (Rs 1.50 a share for FY26), so cash accumulates and funds the group's moves: the Rs 24,180 Cr Allianz buy-out (BFS with promoter-group entities) was paid from internal accruals. Our model has the dividend stream falling to Rs {f0(v(P,'E5')+v(P,'E6')+v(P,'E7'))} Cr in FY28E because Bajaj Finance's declared dividend per share eases to Rs 5.04 for FY27 (the FY26 figure of Rs 6.00 included a Rs 0.60 special) and the insurer's payout normalises to 60%. Parent liquid assets of Rs {f0(v(P,'D29'))} Cr at March 2027 are then consumed by Rs 4,350 Cr of warrant payments and about Rs 600 Cr of capital for the emerging businesses in FY28E, so the parent turns slightly net-borrowed (Rs {abs(v(P,'E29')):,.0f} Cr) until dividends catch up. That is manageable, but it means a bigger BFS dividend is unlikely before FY29E.")

H("4. Bajaj Finance: the engine (about 82% of NAV)")
T([["Bajaj Finance, Rs Cr", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E"],
   ["PAT (standalone)"] + [f0(v(BF, f"{c}4")) for c in "CDEFG"],
   ["PAT attributable (consolidated)"] + [f0(v(BF, f"{c}13")) for c in "CDEFG"],
   ["Net worth (standalone)"] + [f0(v(BF, f"{c}5")) for c in "CDEFG"],
   ["Adjusted BV per share (Rs)"] + [f0(v(BF, f"{c}9")) for c in "CDEFG"],
   ["ROE, avg net worth"] + [pc(v(BF, f"{c}12")) for c in "CDEFG"],
   ["BFS stake (period-end)"] + [pc(v(BF, f"{c}17")) for c in "CDEFG"],
   ["BFS share of attributable PAT"] + [f0(v(BF, f"{c}19")) for c in "CDEFG"]], widths=[5.2, 2.4, 2.4, 2.4, 2.4, 2.4])
src("Source: in-house Bajaj Finance model re-based to the Q2FY27 results (QIP of Rs 11,700 Cr and promoter warrants of Rs 5,800 Cr included).")
B("Bajaj Finance consolidated profit rose 29% in Q2FY27 to Rs 6,367 Cr (H1: Rs 12,447 Cr, +28%) on AUM of Rs 5.85 lakh Cr (+26%); gross NPA 1.06%, net NPA 0.42%, capital adequacy 20.33%. Our FY27E standalone PAT is Rs 22,814 Cr, with H1 at Rs 10,882 Cr.", "Earnings: ")
B("BFS is not a buyer in the Rs 11,700 Cr QIP, so its stake dips from 51.3% to about 50.4%, and recovers to about 50.9% when the Rs 5,800 Cr of warrants (5.7 Cr shares at Rs 1,010, per the in-house model) convert in FY28E. The raise is priced near 6x book, so it adds to look-through book value for BFS.", "Dilution and warrants: ")
B("The valuation uses standalone ABV, which carries Bajaj Housing Finance at cost; consolidated book is higher, and the look-through book value on the next page includes that gap as a balancing item.", "Basis: ")

H("5. The insurers: free in the price, large in the value")
T([["Rs Cr", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E"],
   ["Bajaj General: gross written premium"] + [f0(v(GI, f"{c}4")) for c in "BCDEFG"],
   ["Bajaj General: PBT (Indian GAAP)"] + [f0(v(GI, f"{c}12")) for c in "BCDEFG"],
   ["Bajaj General: PAT"] + [f0(v(GI, f"{c}15")) for c in "BCDEFG"],
   ["Bajaj General: net worth (Ind AS)"] + [f0(v(GI, f"{c}16")) for c in "BCDEFG"],
   ["Bajaj Life: value of new business"] + [f0(v(LI, f"{c}6")) for c in "BCDEFG"],
   ["Bajaj Life: embedded value"] + [f0(v(LI, f"{c}9")) for c in "BCDEFG"],
   ["Bajaj Life: PAT (Indian GAAP)"] + [f0(v(LI, f"{c}8")) for c in "BCDEFG"]], widths=[5.2, 2, 2, 2, 2, 2, 2])
src("Source: BFS Q4FY26 and Q2FY27 filings (Annexures D-E), FY26 annual report MD&A (Bajaj Life embedded value Rs 25,299 Cr); FY27E-30E our estimates; Bajaj Life embedded value is rolled forward by assumption.")
Pg(f"Bajaj General's profit slipped to Rs 898 Cr in H1FY27 from Rs 1,177 Cr as the claim ratio rose to 79.2% (83.7% in Q2 with Rs 75 Cr of natural-catastrophe claims) and the Rs 3,515 Cr distribution shrank the investment float. Solvency is a comfortable 229% against a 150% minimum. Our FY27E PAT is Rs {f0(v(GI,'D15'))} Cr, recovering to Rs {f0(v(GI,'G15'))} Cr by FY30E as the combined ratio improves from 104% toward 103% and premium grows 10-11% a year. Bajaj Life is the faster-growing asset: value of new business was Rs 783 Cr in H1FY27 (+53%; Q2 Rs 512 Cr, +40%), the new-business margin reached 19.2% in FY26 from 14.5%, and solvency is 255%. Reported profit (Rs 106 Cr in H1) understates it because value is created up front; we therefore value Bajaj Life on embedded value plus a multiple of new business, and Bajaj General on book value.", "")
Pg(f"A cross-check on price: when the group bought out Allianz in January 2026 it paid Rs 939 Cr for 1.01% of each insurer, which implies about Rs {f0(v(S,'B47'))} Cr for both companies together. Our base case values the two at Rs {f0(v(S,'B48'))} Cr ({f2(v(S,'B49'))}x that price) and the BFS share of that is Rs {f0(v(S,'C16')+v(S,'C20'))} Cr, about Rs {f0((v(S,'C16')+v(S,'C20'))/v(I,'B6'))} a share. The market, by contrast, is currently ascribing no value to them at all.")

H("6. Look-through earnings and book")
doc.add_picture(os.path.join(D, "chart_pat.png"), width=Cm(15.5))
T([["Rs Cr", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E"],
   ["Share of Bajaj Finance profit"] + [f0(v(LT, f"{c}7")) for c in "CDEFG"],
   ["Share of insurers' profit (Indian GAAP)"] + [f0(v(LT, f"{c}11")) for c in "CDEFG"],
   ["Parent contribution (ex-dividends)"] + [f0(v(LT, f"{c}14")) for c in "CDEFG"],
   ["Emerging businesses, Ind AS and other"] + [f0(v(LT, f"{c}15")) for c in "CDEFG"],
   ["Attributable PAT"] + [f0(v(LT, f"{c}18")) for c in "CDEFG"],
   ["Attributable EPS (Rs)"] + [f0(v(LT, f"{c}19")) for c in "CDEFG"],
   ["Look-through BVPS (Rs)"] + [f0(v(LT, f"{c}36")) for c in "CDEFG"],
   ["P/E at CMP (x)"] + [f1(v(LT, f"{c}40")) for c in "CDEFG"],
   ["P/B at CMP (x)"] + [f2(v(LT, f"{c}41")) for c in "CDEFG"],
   ["Bajaj Finance P/B at its CMP (x)"] + [f2(v(LT, f"{c}43")) for c in "CDEFG"]], widths=[6.2, 2.2, 2.2, 2.2, 2.2, 2.2], bold_rows=(5,))
src("FY25A and FY26A reconcile to reported attributable profit by construction (balancing item Rs -967 Cr and Rs -1,217 Cr: emerging-business losses, unrealised mark-to-market and the Indian GAAP to Ind AS gap at the insurers). The H1FY27 balancing item is Rs -343 Cr.")
Pg(f"Our FY27E attributable profit is Rs {f0(v(LT,'D18'))} Cr (EPS Rs {f0(v(LT,'D19'))}, +{v(LT,'D20')*100:.0f}%), which implies H2 at {f2(v(Q,'E46'))}x H1 mainly because parent tax on the H1 dividends falls in the first half; Bajaj Finance's own H2 is only about 1.1x H1. At CMP BFS trades on {f2(v(LT,'D41'))}x FY27E look-through book against {f2(v(LT,'D43'))}x for Bajaj Finance itself. Owning BFS is economically owning Bajaj Finance at a lower book multiple, with two insurers attached.")

H("7. Valuation")
Pg(f"We use a sum-of-the-parts on NAV, then a holding-company discount. Bajaj Finance is valued at 4.5x Mar-28E adjusted book value (Rs 253 a share), against {f2(v(S,'E6'))}x implied at its current price of Rs {cmp_f:,.0f}, giving Rs {f0(v(S,'C7'))} a share. Bajaj Life is valued at its FY27E embedded value (Rs {f0(v(S,'C12'))} Cr) plus 13x FY27E value of new business, Bajaj General at 4.3x FY27E net worth, and the emerging businesses at cost. NAV per BFS share is Rs {f0(nav_ps)} (Rs {f0(v(S,'B31'))} bear, Rs {f0(v(S,'D31'))} bull); at market, with Bajaj Finance at CMP and everything else at base, it is Rs {f0(v(S,'E31'))}. We assume the discount narrows from {pc(disc_mkt)} to 25% over twelve months.")
T([["Scenario", "Bajaj Finance P/ABV", "Life: x VNB", "General P/B", "Discount", "NAV/share (Rs)", "Fair value (Rs)", "vs CMP"],
   ["Bear", "3.6x", "9x", "3.0x", "35%", f0(v(S, "B31")), f0(v(S, "B33")), f"{v(S,'B35')*100:+.0f}%"],
   ["Base", "4.5x", "13x", "4.3x", "25%", f0(v(S, "C31")), f0(v(S, "C33")), f"{v(S,'C35')*100:+.0f}%"],
   ["Bull", "5.2x", "18x", "5.5x", "15%", f0(v(S, "D31")), f0(v(S, "D33")), f"{v(S,'D35')*100:+.0f}%"]], widths=[1.8, 2.8, 2.0, 2.0, 1.8, 2.6, 2.6, 1.6], bold_rows=(2,), fs=7.5)
sens = [["Discount \\ P/ABV"] + [f"{S.cell(52, 2+j).value:.1f}x" for j in range(5)]]
for i in range(6):
    sens.append([f"{S.cell(53+i,1).value*100:.0f}%"] + [f0(S.cell(53+i, 2+j).value) for j in range(5)])
Pg("Fair value per share (Rs): Bajaj Finance multiple against the holding discount.", "Sensitivity.")
T(sens, widths=[3.2, 2.4, 2.4, 2.4, 2.4, 2.4])
Pg(f"Of the three levers, the Bajaj Finance multiple and the discount matter most; a one-turn change in the general insurer's book multiple moves fair value by under Rs 50 a share. At today's CMP the market is pricing a discount of {pc(disc_mkt)} with Bajaj Finance at {f2(v(S,'E6'))}x FY28E ABV. Reaching the base case needs either a narrower discount or a 4.5x multiple on Bajaj Finance (about 4% above its current multiple).")

H("8. Other holding companies")
T([["Holding company", "Core holdings", "Control", "Observed discount to NAV", "Status"],
   ["Bajaj Finserv", "Bajaj Finance 51.3%, two insurers 77.33%", "Controlling", pc(disc_mkt), "Computed here"],
   ["Cholamandalam Financial Holdings", "Cholamandalam Investment 43.75%, Chola MS General 60%", "De-facto control", "61.3%", "In-house holdco model (Dec-2026)"],
   ["Bajaj Holdings & Investment", "Bajaj Auto, Bajaj Finserv, Maharashtra Scooters", "Promoter-group stakes", "~25-35% recent; ~50% FY24-25", "Public commentary, not computed by us"],
   ["Tata Investment Corporation", "Tata-group and other portfolio", "Minority stakes", "Not computed", "Structure only"],
   ["Jio Financial Services", "Operating subs plus JVs", "Controlling, operating", "Not a pure holdco", "In-house SOTP model"]], widths=[3.6, 4.6, 2.8, 3.2, 3.3], fs=7.5)
Pg("BFS's discount is about half of Cholamandalam Financial Holdings' (61%): BFS receives Rs 3,404 Cr of dividends in a half-year where its Chola counterpart receives Rs 75 Cr in a year, its NAV is spread over a lender and two insurers, and it controls and funds its subsidiaries directly. It is in line with the 25-35% that public commentary attributes to Bajaj Holdings in recent periods (which holds BFS as one of three listed stakes), and well below the ~50% of FY24-25. We have not recomputed the peer discounts from filings; the table is for context.")

H("9. What changes the discount")
B("A payout that follows the subsidiaries' cash flow. DPS of Rs 1.50 is 2.4% of attributable profit; every extra Rs 1 a share is Rs 160 Cr.", "Dividend: ")
B("Conversion of the Rs 5,800 Cr warrants on schedule, and no further Bajaj Finance raise, would leave the parent self-funding by FY29E. A larger-than-modelled insurer dividend would fund FY28E earlier.", "Funding: ")
B("A second quarter of general-insurance claim ratios near 74% (excluding catastrophes and tender business) and Bajaj Life VNB growth sustained above 30% would show the insurers are being under-priced; Q2FY27 had one of the two.", "Insurer delivery: ")
B("Bajaj Finance credit cost or growth disappointing (the single stock is about 82% of NAV); an asset-quality shock lowers NAV and widens the discount at the same time. New labour codes, GST on life premia and risk-based capital for insurers are regulatory risks to insurer profit.", "Risks: ")
B("Any simplification of the group structure (holding-company or minority buy-outs) would close the discount in one step; we have no information that one is planned. The group has shown willingness to buy out partners (Allianz).", "Structure: ")

H("10. Data gaps and assumptions")
B("Prices are public quotes 15 days apart (Bajaj Finance Rs 1,097.85 on 26-Nov from the in-house Bajaj Finance model; BFS Rs 1,865 on 11-Dec). Refresh both on one day in Inputs!B4:B5; the model recalculates.")
B("Bajaj Life embedded value is a Mar-26 figure rolled forward at 14.5% for FY27E (judgement); no later embedded value is in our filings. Insurer FY27E-30E, the emerging-business drag (Rs -800 Cr a year), the 13x VNB multiple, the 4.3x General multiple, 4.5x on Bajaj Finance and the 25% discount are judgement inputs (yellow cells).")
B("The warrant terms (Rs 5,800 Cr at Rs 1,010, converting in FY28E) and the QIP size come from the in-house Bajaj Finance model and the BFS filings; verify against the exchange disclosure. BFS's Rs 5,800 Cr intent is stated in the filings subject to approvals.")
B("Look-through book value ties to reported equity attributable (Rs 77,915 Cr at Mar-26) only through a balancing item of Rs 11,981 Cr, which we carry forward at the FY26A ratio to Bajaj Finance's share of net worth.")
doc.save(os.path.join(D, "Bajaj Finserv Ltd - Holdco Report.docx"))
print("ok")
