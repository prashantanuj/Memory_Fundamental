import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from qbuild import Sheet, old_commentary, old_vals
from blocks import add_mix, growth, stage_section, bs_section, car_section

PATH = "D:/AI Work/NBFCs/Cholamandalam Investment & Finance Company Ltd/Financial Model/Cholamandalam Investment and Finance - Financial Model.xlsx"
O = old_vals("Cholamandalam Investment & Finance Company Ltd")
S = Sheet("QUARTERLY TREND - CHOLAMANDALAM INVESTMENT & FINANCE (standalone, Ind AS, corporate presentation basis) - detailed", "(Rs Cr unless stated)")
ND = "n.d."

S.section("1. INCOME STATEMENT")
S.inp("ti", "Total income", O["Total Income"], fmt="n0", hl=True)
S.inp("fin", "Finance charges", O["Finance Charges"], fmt="n0")
S.calc("nti", "Net income (NTI = total income - finance charges)", "=[ti]-[fin]", fmt="n0", hl=True)
S.inp("opex", "Operating expenses", O["Operating Expenses"], fmt="n0")
S.calc("ppop", "Pre-provision operating profit", "=[nti]-[opex]", fmt="n0", hl=True)
S.inp("cc", "Net credit losses (P&L impairment)", O["Net Credit Losses (P&L Impairment)"], fmt="n0")
S.calc("pbt", "Profit before tax", "=[ppop]-[cc]", fmt="n0", hl=True)
S.inp("tax", "Tax", O["Tax"], fmt="n0")
S.calc("pat", "Profit after tax", "=[pbt]-[tax]", fmt="n0", hl=True)
S.inp("pat_rep", "PAT as reported (check)", O["Profit After Tax"], fmt="n0")
S.calc("pat_chk", "Check: computed PAT - reported PAT", "=[pat]-[pat_rep]", fmt="n0")
growth(S, [("ti", "Total income"), ("fin", "Finance charges"), ("nti", "Net income"), ("opex", "Operating expenses"), ("ppop", "PPOP"), ("cc", "Credit losses"), ("pat", "PAT")])
S.calc("c2i", "Cost to net income (computed)", "=[opex]/[nti]", fmt="p1", bold=True)
S.inp("c2i_rep", "Cost to net income as reported", [0.376, 0.397, 0.391, 0.377, 0.363], fmt="p1")
S.calc("taxr", "Effective tax rate", "=[tax]/[pbt]", fmt="p1")
S.calc("cc_nti", "Credit losses as % of net income", "=[cc]/[nti]", fmt="p1")
S.calc("fin_ti", "Finance charges as % of total income", "=[fin]/[ti]", fmt="p1")
S.sub("Asset ratios as reported (% of average assets, annualised)")
S.inp("r_inc", "Income / assets", [0.148, 0.147, 0.147, 0.150, 0.149], fmt="p1")
S.inp("r_cof", "Cost of funds", [0.070, 0.068, 0.067, 0.066, 0.067], fmt="p1", hl=True)
S.inp("r_nim", "Net income margin (NIM)", [0.078, 0.079, 0.080, 0.084, 0.082], fmt="p1", hl=True)
S.inp("r_exp", "Expense ratio", [0.029, 0.031, 0.031, 0.032, 0.030], fmt="p1")
S.inp("r_loss", "Losses & provisions", [0.018, 0.017, 0.017, 0.015, 0.015], fmt="p1")
S.inp("r_roapbt", "RoA - PBT", [0.031, 0.030, 0.032, 0.038, 0.037], fmt="p1")
S.inp("r_roapat", "RoA - PAT", [0.023, 0.022, 0.024, 0.029, 0.028], fmt="p1", hl=True)
S.calc("nim_c", "Net income x4 / average total assets (computed)", "=[nti]*4/(([ta]+[ta@p])/2)", fmt="p2", cols="CDEF")
S.calc("roa_c", "RoA - computed (PAT x4 / average total assets)", "=[pat]*4/(([ta]+[ta@p])/2)", fmt="p2", cols="CDEF")
S.calc("roe_c", "RoE - computed (PAT x4 / average shareholders' funds)", "=[pat]*4/(([nw]+[nw@p])/2)", fmt="p1", cols="CDEF", bold=True)
S.calc("cof_c", "Finance charges x4 / average borrowings (computed)", "=[fin]*4/(([borr]+[borr@p])/2)", fmt="p2", cols="CDEF")

S.section("2. AUM & DISBURSEMENT")
S.inp("aum", "Assets under management (period-end)", O["Assets Under Management (period-end)"], fmt="n0", hl=True)
S.qoq("aum_q", "AUM - QoQ %", "aum")
S.yoy("aum_y", "AUM - YoY % (Q1FY27 vs Q1FY26)", "aum")
S.inp("disb", "Disbursements (quarter)", O["Disbursements"], fmt="n0", hl=True)
S.qoq("disb_q", "Disbursements - QoQ %", "disb")
S.yoy("disb_y", "Disbursements - YoY %", "disb")
S.calc("disb_aum", "Disbursement / opening AUM (quarterly)", "=[disb]/[aum@p]", fmt="p1", cols="CDEF")
S.sub("Disbursements by business (Rs Cr)")
for k, lab, v in (("d_vf", "Vehicle finance (Auto ecosystem)", [13647, 13539, 16805, 18132, 16503]), ("d_msme", "MSME ecosystem (LAP + SME + SBPL)", [6769, 6597, 7554, 8519, 7151]), ("d_lap", "  of which Loan against property", [4705, 4630, 5285, 5838, 4780]), ("d_cons", "Consumer ecosystem (CSEL + HL + CD + Gold)", [3910, 4306, 5604, 6261, 5958]), ("d_hl", "  of which Home loans", [1764, 1697, 2007, 1895, 1797])):
    S.inp(k, lab, v, fmt="n0", indent=1)
S.calc("d_sum", "Sum of the three ecosystems (check vs total)", "=[d_vf]+[d_msme]+[d_cons]", fmt="n0", bold=True)
S.calc("d_chk", "Check: ecosystems - total disbursements", "=[d_sum]-[disb]", fmt="n0")
S.sub("AUM by business (Rs Cr; managed)")
for k, lab, v in (("a_vf", "Vehicle finance", [104720, 107568, 112937, 119558, 124132]), ("a_msme", "MSME ecosystem", [53734, 56778, 60722, 65171, 67782]), ("a_lap", "  of which Loan against property", [43943, 46302, 49162, 52295, 54130]), ("a_cons", "Consumer ecosystem", [33694, 34813, 37064, 39605, 41671]), ("a_hl", "  of which Home loans", [19399, 20405, 21691, 22688, 23644])):
    S.inp(k, lab, v, fmt="n0", indent=1)
S.calc("a_sum", "Sum of the three ecosystems", "=[a_vf]+[a_msme]+[a_cons]", fmt="n0", bold=True)
S.calc("a_oth", "Other / unallocated (company AUM less ecosystems)", "=[aum]-[a_sum]", fmt="n0")
for k, lab in (("a_vf", "Vehicle finance"), ("a_msme", "MSME ecosystem"), ("a_cons", "Consumer ecosystem")):
    S.calc(f"{k}_mix", f"{lab} - % of ecosystem AUM", f"=[{k}]/[a_sum]", fmt="p1", indent=1)
    S.qoq(f"{k}_q", f"{lab} AUM - QoQ %", k)
S.sub("Segment profitability (Rs Cr; PBT as reported by business)")
for k, lab, v in (("p_vf", "PBT - Vehicle finance", [628, 691, 758, 1067, 945]), ("p_msme", "PBT - MSME ecosystem", [482, 524, 562, 633, 692]), ("p_cons", "PBT - Consumer ecosystem", [222, 220, 248, 310, 395])):
    S.inp(k, lab, v, fmt="n0")
S.calc("p_sum", "Sum of segment PBT", "=[p_vf]+[p_msme]+[p_cons]", fmt="n0", bold=True)
S.calc("p_gap", "Company PBT less segment PBT (treasury / unallocated)", "=[pbt]-[p_sum]", fmt="n0")
S.calc("p_vf_roa", "VF PBT x4 / average VF AUM", "=[p_vf]*4/(([a_vf]+[a_vf@p])/2)", fmt="p2", cols="CDEF")
S.calc("p_msme_roa", "MSME PBT x4 / average MSME AUM", "=[p_msme]*4/(([a_msme]+[a_msme@p])/2)", fmt="p2", cols="CDEF")
S.calc("p_cons_roa", "Consumer PBT x4 / average consumer AUM", "=[p_cons]*4/(([a_cons]+[a_cons@p])/2)", fmt="p2", cols="CDEF")
S.sub("Segment net credit losses (Rs Cr; Q4 = FY26 less 9M where derived)")
S.inp("n_vf", "Net credit losses - Vehicle finance", [558, 552, 550, "=2121-558-552-550", 607], fmt="n0")
S.inp("n_msme", "Net credit losses - MSME ecosystem", [61, 72, 73, "=320-61-72-73", 101], fmt="n0")
S.inp("n_cons", "Net credit losses - Consumer ecosystem", [270, 277, 293, 273, 223], fmt="n0")
S.calc("n_vf_r", "VF credit losses x4 / average VF AUM", "=[n_vf]*4/(([a_vf]+[a_vf@p])/2)", fmt="p2", cols="CDEF")
S.calc("n_msme_r", "MSME credit losses x4 / average MSME AUM", "=[n_msme]*4/(([a_msme]+[a_msme@p])/2)", fmt="p2", cols="CDEF")
S.calc("n_cons_r", "Consumer credit losses x4 / average consumer AUM", "=[n_cons]*4/(([a_cons]+[a_cons@p])/2)", fmt="p2", cols="CDEF")

S.section("3. BORROWINGS & FUNDING MIX")
S.calc("borr", "Borrowings (balance sheet)", "=[b_borr]", fmt="n0", hl=True)
S.qoq("borr_q", "Borrowings - QoQ %", "borr")
S.sub("Mix by instrument (% of total borrowings; Q4FY26 & Q1FY27 rounding)")
for k, lab, v in (("m_t2", "Tier II capital", [0.07, 0.06, 0.06, 0.06, 0.07]), ("m_btl", "Bank term loans", [0.44, 0.43, 0.43, 0.42, 0.43]), ("m_deb", "Debentures (private)", [0.12, 0.11, 0.11, 0.12, 0.14]), ("m_ifi", "IFI", [0.07, 0.07, 0.06, 0.07, 0.06]), ("m_ecb", "ECB / FCNR", [0.07, 0.07, 0.07, 0.07, 0.07]), ("m_sec", "Securitisation", [0.14, 0.16, 0.15, 0.15, 0.15]), ("m_cc", "CC / WCDL & STL", [0.03, 0.02, 0.03, 0.02, 0.01]), ("m_cp", "Commercial paper / ICD", [0.03, 0.05, 0.06, 0.05, 0.05]), ("m_ccd", "CCD", [0.01, 0.01, 0.01, 0.003, 0.003]), ("m_pub", "Debentures (public)", [0.02, 0.02, 0.02, 0.02, 0.02])):
    S.inp(k, lab, v, fmt="p1", indent=1)
S.calc("m_tot", "Total mix (check ~100%; chart rounding)", "=SUM([m_t2],[m_btl],[m_deb],[m_ifi],[m_ecb],[m_sec],[m_cc],[m_cp],[m_ccd],[m_pub])", fmt="p1")
S.calc("m_sec_amt", "Securitisation (Rs Cr = mix x borrowings)", "=[m_sec]*[borr]", fmt="n0", indent=1)
S.calc("m_btl_amt", "Bank term loans (Rs Cr)", "=[m_btl]*[borr]", fmt="n0", indent=1)
S.calc("m_mkt", "Market-linked share (debentures + CP + public)", "=[m_deb]+[m_cp]+[m_pub]+[m_ccd]", fmt="p1")
S.calc("de", "Borrowings / shareholders' funds (x)", "=[borr]/[nw]", fmt="x2", hl=True)
S.calc("b_aum", "Borrowings / AUM", "=[borr]/[aum]", fmt="p1")

S.section("4. ASSET QUALITY - STAGE-WISE (Ind AS) & ECL")
stage_section(S, [("s1", "Stage 1 (gross assets)", [179548, 185338, 195956, 209689, 216420]), ("s2", "Stage 2", [5833, 6116, 6020, 5486, 6263]), ("s3", "Stage 3 (GNPA)", [6040, 6627, 7013, 6767, 7565])],
              [("e1", "ECL - Stage 1", [643, 657, 698, 727, 747]), ("e2", "ECL - Stage 2", [496, 512, 498, 444, 494]), ("e3", "ECL - Stage 3", [2640, 2865, 3018, 3200, 3459])], fmt="n0", cc="cc")
S.calc("s23", "Stage 2 + 3 as % of gross assets", "=([s2]+[s3])/[s_tot]", fmt="p2")
S.inp("pcr_rep", "Stage 3 coverage as reported", O["Coverage Ratio - Stage 3 (%)"], fmt="p1")
S.inp("gnpa_rbi", "GNPA - RBI / IRACP basis (%; reported where disclosed)", O["GNPA - RBI / IRACP (%)"], fmt="p2")
S.note("Stage-3 PCR rose from 43% to 47% in Q4FY26 on a lower Stage-3 base after write-offs; Q1FY27 Stage 3 +12% QoQ on seasonal/CV stress. RBI-basis GNPA runs ~120 bps above Ind AS Stage 3.")

S.section("5. BALANCE SHEET (period-end)")
bs_section(S,
           [("b_eq", "Shareholders' fund (net worth)", [24715, 25895, 27577, 30404, 32078])],
           [("b_borr", "Borrowings", [181304, 187515, 197810, 210867, 220247]), ("b_ofl", "Other financial liabilities (derivatives, payables, other)", ["=323+68+1502+833", "=239+64+1458+934", "=199+80+1858+940", "=86+117+2225+1009", "=116+74+1396+1096"]), ("b_nfl", "Non-financial liabilities", [360, 365, 397, 361, 641])],
           [("a_cash", "Cash & bank balances", [10779, 10329, 11224, 14611, 15150]), ("a_der", "Derivative financial instruments", [318, 713, 836, 1701, 1604]), ("a_rec", "Receivables", [374, 396, 462, 492, 808]), ("loans", "Loans (net of provisions)", [187642, 194046, 204776, 217571, 225548]), ("a_inv", "Investments", [6474, 7183, 7690, 6638, 8213]), ("a_ofa", "Other financial assets", [495, 558, 652, 840, 919]), ("a_nfa", "Non-financial assets", [3024, 3244, 3221, 3216, 3407])],
           fmt="n0")
S.calc("liq", "Cash + investments as % of total assets", "=([a_cash]+[a_inv])/[ta]", fmt="p1")
S.calc("loans_q", "Net loans - QoQ %", "=[loans]/[loans@p]-1", fmt="g1", cols="CDEF", indent=1)
S.calc("loan_chk", "Net loans vs gross assets less ECL (diff, Rs Cr)", "=[loans]-([s_tot]-[etot])", fmt="n0")

car_section(S, tot=[0.1996, 0.2000, 0.1916, 0.1921, 0.1981], t1=[0.1431, 0.1459, 0.1421, 0.1473, 0.1481], t2=[0.0565, 0.0541, 0.0495, 0.0448, 0.0500])
S.note("CRAR on RBI basis per corporate presentation capital-adequacy charts; minimum 15% (Tier I 10%).")

add_mix(S, "Cholamandalam")
S.note("Source: Q1FY26-Q1FY27 corporate presentations (P&L summary, balance sheet, stagewise provision summary, business-wise disbursement/AUM and P&L pages, borrowing profile, CAR). Totals recomputed with formulas; Q4 segment credit-loss figures derived from FY less 9M.")

if __name__ == "__main__":
    last, errs = S.write(PATH, carry_note=old_commentary(PATH))
    print("rows to", last, "errors:", errs)
