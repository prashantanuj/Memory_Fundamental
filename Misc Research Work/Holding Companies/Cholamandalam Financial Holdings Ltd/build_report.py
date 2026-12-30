import openpyxl, os
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

D = r"D:\AI Work\Misc Research Work\Holding Companies\Cholamandalam Financial Holdings Ltd"
wb = openpyxl.load_workbook(os.path.join(D, "Cholamandalam Financial Holdings - Holdco Model.xlsx"), data_only=True)
S, LT, CF, CM, P, I = (wb[n] for n in ["SOTP", "Look-through", "Chola Fin", "Chola MS", "Parent", "Inputs"])
v = lambda ws, a: ws[a].value
NAVY = "#1F3864"; TEAL = "#2E75B6"; GREY = "#7F7F7F"; AMB = "#C55A11"

# ---------- charts
fig, ax = plt.subplots(figsize=(7.2, 3.3), dpi=200)
labs = ["CFHL market\ncap", "CIFC stake\nat CIFC CMP", "SOTP value (CIFC at CMP,\nChola MS at 1.8x P/B)", "SOTP value (base multiples,\nnet of QIP funding)", "Fair value\n(50% discount)"]
mc = v(S, "B34"); cifc = v(S, "B35"); nav_mkt = v(S, "E24"); nav_b = v(S, "C24"); fvm = v(S, "C27") * v(I, "B6")
vals = [mc, cifc, nav_mkt, nav_b, fvm]
cols = [AMB, TEAL, TEAL, NAVY, "#548235"]
b = ax.bar(labs, [x / 1000 for x in vals], color=cols, width=0.6)
for r, x in zip(b, vals):
    ax.text(r.get_x() + r.get_width() / 2, x / 1000 + 1.2, f"{x/1000:,.1f}", ha="center", fontsize=8, fontweight="bold")
ax.set_ylabel("Rs '000 Cr", fontsize=8); ax.tick_params(labelsize=7)
for s in ("top", "right"): ax.spines[s].set_visible(False)
ax.set_title("The market values all of CFHL at 41% of its CIFC stake alone", fontsize=9, loc="left", fontweight="bold")
plt.tight_layout(); plt.savefig(os.path.join(D, "chart_nav.png")); plt.close()

yrs = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E"]
c_ci = [v(LT, f"{c}8") for c in "CDEFG"]; c_ms = [v(LT, f"{c}11") for c in "CDEFG"]; c_p = [v(LT, f"{c}14") + v(LT, f"{c}15") for c in "CDEFG"]
fig, ax = plt.subplots(figsize=(7.2, 3.0), dpi=200)
ax.bar(yrs, c_ci, color=NAVY, label="Share of CIFC profit", width=0.55)
ax.bar(yrs, c_ms, bottom=c_ci, color=TEAL, label="Share of Chola MS profit", width=0.55)
for i, (a, b2) in enumerate(zip(c_ci, c_ms)):
    ax.text(i, a + b2 + 80, f"{a+b2+c_p[i]:,.0f}", ha="center", fontsize=8, fontweight="bold")
ax.legend(fontsize=7, frameon=False, loc="upper left"); ax.tick_params(labelsize=7)
ax.set_ylabel("Rs Cr", fontsize=8)
for s in ("top", "right"): ax.spines[s].set_visible(False)
ax.set_title("Attributable PAT (label) - CIFC is 93-100% of it", fontsize=9, loc="left", fontweight="bold")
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

# ---------- title
p = doc.add_paragraph(); r = p.add_run("Cholamandalam Financial Holdings Ltd"); r.bold = True; r.font.size = Pt(20); r.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
p = doc.add_paragraph(); r = p.add_run("A 43.75% stake in a compounding lender, held at a 61% discount"); r.font.size = Pt(12); r.italic = True
p = doc.add_paragraph(); r = p.add_run("Holding company | NSE: CHOLAHLDNG | BSE: 504973 | Core investment company (CIC-ND-SI) | Prepared 24-Dec-2026 | Not rated"); r.font.size = Pt(8.5); r.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

T([["Key data", "", "", ""],
   ["CMP (17-Dec-2026)", f"Rs {cmp_h:,.0f}", "Market cap", f"Rs {f0(v(S,'B34'))} Cr"],
   ["Base fair value (50% discount)", f"Rs {f0(fv_b)}  ({ups*100:+.0f}%)", "Bear / Bull", f"Rs {f0(fv_bear)} / Rs {f0(fv_bull)}"],
   ["SOTP value per share (base)", f"Rs {f0(nav_ps)}", "Discount to SOTP value at market", pc(disc_mkt)],
   ["FY26A / FY28E attributable EPS", f"Rs {f0(v(LT,'C18'))} / Rs {f0(v(LT,'E18'))}", "P/B on look-through BVPS FY27E", f"{f2(v(LT,'D40'))}x"],
   ["CIFC share of base SOTP value", pc(v(S,'C9')/(v(S,'C24')+v(I,'B29'))), "CFHL DPS FY26 (final)", "Rs 1.30 (0.09% yield)"]], widths=[5.2, 4.3, 4.6, 3.4], bold_rows=())

H("1. Investment view")
Pg(f"CFHL is a pass-through for two Murugappa group financial businesses: a 43.75% stake in Cholamandalam Investment & Finance (CIFC, listed, Rs {f0(v(I,'B4')*v(I,'B7'))} Cr at market) and 60% of Cholamandalam MS General Insurance (unlisted, JV with Mitsui Sumitomo). At Rs {cmp_h:,.0f} the company is worth Rs {f0(v(S,'B34'))} Cr in the market, which is {pc(v(S,'B36'))} of the value of the CIFC stake alone. H1FY27 profit attributable to CFHL shareholders was Rs 1,449 Cr, up 28%, even though the insurer made only Rs 8 Cr. After valuing the insurer at 1.8x book and the small holdings at book, the market discount to SOTP value is {pc(disc_mkt)}.", "What we think.")
Pg(f"The discount has a reason. CFHL receives Rs 74.6 Cr a year from CIFC (a flat Rs 2 per share on 37.29 Cr shares) while its share of CIFC's profit is Rs {f0(v(LT,'C8'))} Cr, so only about 3% of the economics reach the parent in cash. The insurer earns almost nothing in FY27E (H1 PAT Rs 8 Cr) and pays no dividend. Minority shareholders get no control premium because the promoter group controls CIFC and CFHL's stake sits inside that control: they can neither sell nor steer it, and the payout and any dilution are the promoter group's call. We think those points justify a wide discount, but not 61%: our base case assumes it narrows to 50%, which gives a fair value of Rs {f0(fv_b)} ({ups*100:+.0f}%). The bear case (60% discount, 3.0x P/ABV on CIFC, 1.0x P/B on the insurer) is Rs {f0(fv_bear)}, {abs(v(S,'B29'))*100:.0f}% below the current price, so the downside is limited while the SOTP value compounds at ~25% a year as CIFC grows.", "Why it is not 'cheap for nothing'.")
Pg("Fair value is our estimate, not a rating. The call is on the discount, not on the SOTP value: if CIFC delivers and the discount holds at 61%, the stock still compounds at the SOTP value growth rate.", "How to read this.")
doc.add_picture(os.path.join(D, "chart_nav.png"), width=Cm(16.2))
src("Source: company filings (FY26 annual report), in-house CIFC model, our estimates. Prices are public quotes from 17-22 Dec 2026 and not same-day.")

H("2. What CFHL owns")
T([["Holding", "Stake", "Cost (Rs Cr)", "Value at base (Rs Cr)", "How valued"],
   ["Cholamandalam Investment & Finance (listed)", "43.75%", "1,009.9", f0(v(S, "C9")), "3.8x P/ABV on Mar-28E ABV (Rs 525)"],
   ["Chola MS General Insurance (unlisted)", "60.0%", "265.2", f0(v(S, "C15")), "1.8x P/B on FY27E net worth"],
   ["Chola MS Risk Services (JV)", "49.5%", "1.0", f1(v(S, "C18")), "Share of net worth"],
   ["Strategic equity (Carborundum, Kartik, Murugappa Mgmt)", "-", "17.3 (FV)", f1(v(S, "C19")), "Fair value"],
   ["Parent cash & bank less liabilities, less QIP take-up funding", "-", "-", f1(v(S, "C20")), "Book; Rs ~2,190 Cr borrowed"],
   ["SOTP value", "", "", f0(v(S, "C24")), ""]], widths=[6.4, 1.6, 2.2, 3.0, 4.6], bold_rows=(6,))
Pg("CIFC is treated as a subsidiary for consolidation because CFHL has de-facto control under Ind AS 110, even though it holds under half of the shares. That is why consolidated profit of Rs 5,485 Cr dwarfs what belongs to CFHL shareholders (Rs 2,441 Cr); non-controlling interests take 55%. For valuation we use the shareholder-attributable numbers, and the stake cost of the subsidiaries is netted out of the parent's own equity so that nothing is counted twice (the parent residual is Rs 123.5 Cr).")

H("3. The parent: a small cheque book")
T([["Rs Cr", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E"],
   ["Dividend income (subsidiaries)"] + [f1(v(P, f"{c}5") + v(P, f"{c}6")) for c in "BCDEFG"],
   ["Interest + service + other"] + [f1(v(P, f"{c}7") + v(P, f"{c}8") + v(P, f"{c}9")) for c in "BCDEFG"],
   ["Parent PAT"] + [f1(v(P, f"{c}14")) for c in "BCDEFG"],
   ["DPS (Rs, FV Re 1)"] + [f2(v(P, f"{c}20")) for c in "BCDEFG"],
   ["Payout, % of parent PAT"] + [pc(v(P, f"{c}22")) for c in "BCDEFG"],
   ["Cash & bank"] + [f0(v(P, f"{c}30")) for c in "BCDEFG"]], widths=[5.2, 2, 2, 2, 2, 2, 2])
src("Source: CFHL FY26 annual report (p110-113, p120); FY27E-30E our estimates. FY26A PAT Rs 70.41 Cr; EPS Rs 3.75.")
Pg(f"The parent's income is {pc(v(P,'C17'))} dividends from CIFC, which does not move because CIFC has paid Rs 2 per share every year since FY2013. The parent has no operating leverage, and holding the CIFC stake constant through the QIP changes its profile: CFHL is assumed to borrow about Rs {f0(v(I,'B29'))} Cr at {v(I,'B30')*100:.1f}% for its pro-rata share, a finance cost of about Rs {f0(v(P,'E18'))} Cr a year against Rs 75 Cr of dividends. Parent PAT therefore turns negative from FY28E (Rs {f0(v(P,'E14'))} Cr) and parent cash runs out in FY28E, so the take-up would need further funding or a larger CIFC dividend. Every extra Re 1 per CIFC share is Rs 37 Cr of cash to CFHL.")

H("4. CIFC: the engine (95% of SOTP value)")
T([["CIFC, Rs Cr", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E"],
   ["PAT (standalone)"] + [f0(v(CF, f"{c}4")) for c in "CDEFG"],
   ["Net worth"] + [f0(v(CF, f"{c}5")) for c in "CDEFG"],
   ["Adjusted BV per share (Rs)"] + [f0(v(CF, f"{c}9")) for c in "CDEFG"],
   ["ROE, avg net worth"] + [pc(v(CF, f"{c}12")) for c in "CDEFG"],
   ["CFHL stake (period-end)"] + [pc(v(CF, f"{c}16")) for c in "CDEFG"],
   ["CFHL share of PAT"] + [f0(v(CF, f"{c}19")) for c in "CDEFG"]], widths=[5.2, 2.4, 2.4, 2.4, 2.4, 2.4])
src("Source: in-house CIFC model re-based 25-Nov-2026 to H1FY27 results and the Q2FY27 call.")
B("Chola (CIFC) guided FY27 AUM growth of 22-23% and credit cost near 1.5%, and delivered H1FY27 PAT of Rs 3,284 Cr (+43%). Our FY27E PAT is Rs 6,991 Cr (+34%).", "Earnings: ")
B("CIFC's Rs 5,000 Cr QIP (Rs 3,000 Cr equity plus Rs 2,000 Cr convertible debentures) was approved by shareholders in December 2026 and, per press reports, allotted that month; we have not seen the exchange filing. We hold CFHL's stake constant at 43.75%, so CFHL is assumed to take its pro-rata share of about Rs 2,190 Cr, funded by borrowing at 8.5%. The amount is deducted from SOTP value and its interest is charged to the parent. CFHL's participation is not confirmed; our in-house CIFC forecasts still show an all-equity raise in FY28E.", "QIP and stake: ")
B("CIFC's capital adequacy was 19.21% at Mar-26 and 20.62% at Sep-26 against a 15% minimum; the stake is only worth what CIFC's growth can fund, so equity raises are a feature of the story rather than a risk.", "Capital: ")

H("5. Chola MS: the drag, and the option")
T([["Chola MS, Rs Cr", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E"],
   ["Gross written premium"] + [f0(v(CM, f"{c}4")) for c in "BCDEFG"],
   ["Combined ratio"] + [pc(v(CM, f"{c}7")) for c in "BCDEFG"],
   ["PBT"] + [f0(v(CM, f"{c}13")) for c in "BCDEFG"],
   ["PAT"] + ["n.a."] + [f0(v(CM, f"{c}15")) for c in "CDEFG"],
   ["Net worth"] + ["n.a."] + [f0(v(CM, f"{c}16")) for c in "CDEFG"]], widths=[4.6, 2.1, 2.1, 2.1, 2.1, 2.1, 2.1])
src("Source: FY25-26 from CFHL annual report (Ind AS basis for consolidation); FY27E-30E our estimates. FY25 PAT not disclosed in the filing we hold.")
Pg(f"FY26 PBT roughly halved to Rs 342 Cr from Rs 650 Cr (PAT Rs 253 Cr) as the combined ratio went from 110.0% to 115.2%, on a motor own-damage loss ratio that moved from 71-73% to over 80%. FY27 has started worse. Q1FY27 PAT was Rs 128 Cr, but Q2 was a post-tax loss of Rs 120 Cr on NATCAT events and elevated motor claims, leaving H1 PAT at Rs 8 Cr against Rs 165 Cr a year ago, on gross premium up 6% to Rs 4,618 Cr. The investment book was flat at Rs 18,937 Cr. We assume a modest H2 (PBT Rs 60 Cr), which gives FY27E PAT of Rs {f0(v(CM,'D15'))} Cr, then a recovery to a 115.0% combined ratio in FY28E and 110.5% by FY30E. The insurer adds about 4-6% of attributable profit in FY28E-30E, and the 60% stake is worth Rs {f0(v(S,'C15'))} Cr, {pc(v(S,'C15')/(v(S,'C24')+v(I,'B29')))} of SOTP value. A one-turn change in the P/B multiple moves fair value by only about Rs 50 a share, so this is a small input to the valuation. It matters more to sentiment: IFRS adoption (now due 1-Apr-2027) and the shift to risk-based capital will tell investors whether the insurer needs capital or can start paying out.", "")

H("6. Look-through earnings and book")
doc.add_picture(os.path.join(D, "chart_pat.png"), width=Cm(15.5))
T([["Rs Cr", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E"],
   ["Share of CIFC profit"] + [f0(v(LT, f"{c}8")) for c in "CDEFG"],
   ["Share of Chola MS profit"] + [f0(v(LT, f"{c}11")) for c in "CDEFG"],
   ["Parent contribution and adjustments"] + [f0(v(LT, f"{c}14") + v(LT, f"{c}15")) for c in "CDEFG"],
   ["Attributable PAT"] + [f0(v(LT, f"{c}16")) for c in "CDEFG"],
   ["Attributable EPS (Rs)"] + [f0(v(LT, f"{c}18")) for c in "CDEFG"],
   ["Look-through BVPS (Rs)"] + [f0(v(LT, f"{c}35")) for c in "CDEFG"],
   ["P/E at CMP (x)"] + [f1(v(LT, f"{c}39")) for c in "CDEFG"],
   ["P/B at CMP (x)"] + [f2(v(LT, f"{c}40")) for c in "CDEFG"],
   ["CIFC P/B at its CMP (x)"] + [f2(v(LT, f"{c}42")) for c in "CDEFG"]], widths=[6, 2.2, 2.2, 2.2, 2.2, 2.2], bold_rows=(4,))
src("The FY26A bridge ties to reported attributable profit of Rs 2,441.29 Cr (a Rs 4.5 Cr balancing item) and look-through book value is within 0.6% of reported equity of Rs 15,454 Cr.")
Pg(f"At CMP CFHL trades on {f2(v(LT,'D40'))}x FY27E look-through book against {f2(v(LT,'D42'))}x for CIFC itself, and on about {pc(v(LT,'D43'))} of CIFC's earnings multiple. Owning CFHL is economically owning CIFC at roughly half the multiple, with an insurer attached for free and a 0.1% dividend yield.")
Pg("The reported H1FY27 attributable profit of Rs 1,449 Cr (+28% year on year) is reproduced within Rs 2 Cr by our stake arithmetic for each quarter (Q2FY27 Actuals tab). Our FY27E of Rs 3,076 Cr implies H2 at about 1.1x H1, in line with CIFC's Q2 run-rate.")

H("7. Valuation")
Pg(f"We use a sum-of-the-parts on SOTP value, then apply a holding-company discount. CIFC is valued at 3.8x Mar-28E adjusted book value (Rs 525 a share), against 3.3x implied at its current price of Rs {cmp_c:,.0f}, giving Rs 1,994 a share. The insurer is valued at 1.8x FY27E net worth. The parent residual and other holdings add Rs 151 Cr. The SOTP value per CFHL share is Rs {f0(nav_ps)} (Rs {f0(v(S,'B25'))} bear, Rs {f0(v(S,'D25'))} bull). We assume the discount narrows from {pc(disc_mkt)} to 50% over twelve months.")
T([["Scenario", "CIFC P/ABV", "Chola MS P/B", "Discount", "SOTP value/share (Rs)", "Fair value (Rs)", "vs CMP"],
   ["Bear", "3.0x", "1.0x", "60%", f0(v(S, "B25")), f0(v(S, "B27")), f"{v(S,'B29')*100:+.0f}%"],
   ["Base", "3.8x", "1.8x", "50%", f0(v(S, "C25")), f0(v(S, "C27")), f"{v(S,'C29')*100:+.0f}%"],
   ["Bull", "4.5x", "2.8x", "40%", f0(v(S, "D25")), f0(v(S, "D27")), f"{v(S,'D29')*100:+.0f}%"]], widths=[2.4, 2.4, 2.6, 2.2, 2.8, 2.8, 2.0], bold_rows=(2,))
sens = [["Discount \\ P/ABV"] + [f"{S.cell(42, 2+j).value:.1f}x" for j in range(5)]]
for i in range(6):
    sens.append([f"{S.cell(43+i,1).value*100:.0f}%"] + [f0(S.cell(43+i, 2+j).value) for j in range(5)])
Pg("Fair value per share (Rs): CIFC multiple against the holding discount.", "Sensitivity.")
T(sens, widths=[3.2, 2.4, 2.4, 2.4, 2.4, 2.4])
Pg("The sensitivity says the discount matters about as much as the CIFC multiple. At today's CMP the market is pricing roughly a 60% discount with CIFC at about 3.3x FY28E ABV, its current multiple. Reaching the base case needs a 3.8x multiple on CIFC (a ~15% re-rating) or a narrower discount.")

H("8. Other holding companies")
T([["Holding company", "Core holdings", "Control", "Observed discount to SOTP value", "Status"],
   ["CFHL", "CIFC 43.75%, Chola MS 60%", "De-facto", pc(disc_mkt), "Computed here"],
   ["Bajaj Holdings & Investment", "Bajaj Auto, Bajaj Finserv, Maharashtra Scooters", "Promoter-group stakes", "~25-35% recent; ~50% FY24-25", "Public commentary, not computed by us"],
   ["Tata Investment Corporation", "Tata-group and other portfolio", "Minority stakes", "Not computed", "Structure only"],
   ["Jio Financial Services", "Operating subs plus JVs", "Controlling, operating", "Not a pure holdco", "In-house SOTP model"],
   ["Bajaj Finserv", "Bajaj Finance, Bajaj Allianz", "Controlling", "Trades on SOTP; no discount", "Contrast case"]], widths=[3.6, 4.4, 2.9, 3.2, 3.4], fs=7.5)
Pg("CFHL's discount is wider than the one the market has applied to Bajaj Holdings in recent periods (public commentary puts that at 25-35%, against ~50% in FY24-25). Three differences explain much of that gap: (1) CFHL's SOTP value is 95% a single listed stock, so there is no diversification benefit; (2) its dividend yield is about 0.1% against a few percent for the older holdcos; (3) the second asset is currently earning almost nothing. We have not recomputed the peer discounts from filings, and the peer table is for context rather than a derived target.")

H("9. What changes the discount")
B("A higher CIFC payout. Rs 2 per share has not changed since FY2013, while CIFC's PAT roughly doubled between FY23 and FY26.", "Dividend: ")
B("Any move by the promoter group to merge, swap or collapse the holding layer would close the discount in one step. We have no information that one is planned; this is an option value, not a forecast.", "Simplification: ")
B("Chola MS combined ratio below 115% in H2FY27, an IFRS/RBC outcome that does not need new equity, and a first dividend.", "Insurer recovery: ")
B("CIFC credit cost or growth disappointing (the single stock drives 95% of SOTP value); an asset-quality shock lowers SOTP value and widens the discount at the same time.", "Risks: ")
B("A Supreme Court ruling on motor third-party claims for homemakers (no provision made; review petition pending); a soft reinsurance market; the draft insurance-commission reform that touches CIFC's fee income.", "Insurer and regulatory risks: ")

H("10. Data gaps and assumptions")
B("Prices are public quotes, five days apart (CFHL 17-Dec, CIFC 22-Dec). Refresh both on one day in Inputs!B4:B5; the model recalculates.")
B("CFHL's Q1FY27 and Q2FY27 result filings from BSE (14-Aug and 6-Nov-2026) are now in the model and saved in Source Data. The two profit figures seen in the press are the same result: Rs 1,520 Cr is total consolidated PAT and Rs 642.6 Cr is the share attributable to CFHL shareholders (the rest is non-controlling interest).")
B("Chola MS H2FY27E (PBT Rs 60 Cr) and FY28E-30E, the Chola MS multiple, the 3.8x CIFC multiple and the 50% discount are judgement inputs (yellow cells in the model). The insurer's FY25 PAT is not available from the filings we hold.")
B("The CIFC forecast comes from the in-house CIFC model and includes an all-equity Rs 5,000 Cr QIP in FY28E, whereas the announced raise is Rs 3,000 Cr equity plus Rs 2,000 Cr CCDs allotted in December 2026. CFHL's stake is held constant at 43.75%, so its pro-rata take-up (about Rs 2,190 Cr) is assumed to be debt-funded; its participation is not confirmed.")
doc.save(os.path.join(D, "Cholamandalam Financial Holdings Ltd - Holdco Report.docx"))
print("ok")
