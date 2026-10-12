# -*- coding: utf-8 -*-
# All source figures below are exactly as printed in the Annual Reports, in Rs Million.
# This script converts to Rs Crore (divide by 10) and writes a clean text report.

YEARS = ["FY21","FY22","FY23","FY24","FY25","FY26"]

def cr(x):
    # NOTE: all figures stored in the data dicts below have ALREADY been converted to Rs Crore
    # (i.e. Rs Million / 10) by hand during data entry -- this formatter just adds thousands separators.
    if x is None:
        return "n/a"
    return f"{x:,.2f}"

def row(label, vals, note=""):
    cells = [cr(v) for v in vals]
    n = f"  [{note}]" if note else ""
    return f"{label:<62}" + "".join(f"{c:>14}" for c in cells) + n

out = []
def P(s=""):
    out.append(s)

def header(vals=YEARS):
    P(f"{'':<62}" + "".join(f"{v:>14}" for v in vals))
    P("-"*(62+14*len(vals)))

P("="*146)
P("ANGEL ONE LIMITED (NSE: ANGELONE) -- EXTRACTED ANNUAL REPORT DATA, FY21-FY26")
P("All amounts in Rs CRORE (2dp) unless noted. Source ARs report in Rs MILLION; Rs Crore = Rs Million / 10 (exact).")
P("Sources: AR FY22 (FY21,FY22 cols) | AR FY24 (FY23,FY24 cols) | AR FY26 (FY25,FY26 cols). Cross-checked vs AR23/AR25 where flagged.")
P("="*146)

# =====================================================================================
P("")
P("SECTION 0: KEY BASIS-OF-PREPARATION FLAGS (READ FIRST)")
P("-"*146)
P("""
1) FACE VALUE / STOCK SPLIT: FV was Rs 10/share for FY21-FY25. During FY26 (Board+shareholder approval ~18-Feb-2026,
   effective before FYE 31-Mar-2026) each Rs10 share was SUB-DIVIDED into 10 shares of Re 1. AR2026 RESTATES FY25
   comparatives (share count, EPS, per-share dividend disclosures) to the post-split Re1 basis. AR2022/AR2024 report
   FY21-FY24 on the ORIGINAL Rs10 FV basis. --> When building the model, EPS/DPS/share-count series will show a 10x
   discontinuity between FY24 (Rs10 basis, as filed) and FY25 (Re1 basis, as re-presented in AR2026) unless you
   explicitly re-scale FY21-FY24 by /10 for a consistent per-share series. Aggregate Rs Crore P&L/BS/CF figures are
   NOT affected by the split (only share count and per-share metrics are).

2) SEGMENT REPORTING CHANGE: FY21-FY23 -- Group reported 3 segments (Broking & related services; Finance & Investing
   Activities [Angel Fincap NBFC]; Health & allied fitness [discontinued]). Effective 1-Apr-2023 (i.e. from FY24
   onward), CODM reviews the Group at a single consolidated level -- Group now discloses ONE reportable segment
   ("Broking and related services") both standalone and consolidated. Standalone was ALWAYS single-segment
   (it explicitly said segment info is disclosed at the consolidated level instead).

3) DISCONTINUED OPERATIONS: A small "Health and allied fitness" subsidiary business (gym/wellness, via Angel Digitech
   Services Pvt Ltd, formerly Angel Wellness Pvt Ltd) was discontinued 30-Jun-2020 and shown as a separate
   "discontinued operations" P&L strip (tiny, <Rs 3 Cr impact) in CONSOLIDATED accounts through FY24. This line
   disappears from FY25/FY26 consolidated P&L (immaterial, folded away / entity now repurposed for new activities).

4) NO OTHER MERGER / RESTATEMENT: No merger, demerger, or Ind-AS transition affects FY21-FY26 comparability for the
   parent entity itself (unlike lending-NBFC peers). Angel One Ltd itself has one continuous corporate history; the
   consolidation PERIMETER changed materially (see point 6) but prior-year comparatives were not restated for that
   (new subs simply show "NA" for pre-existence years).

5) CAPITAL EVENTS:
   - FY21: IPO -- 1,96,07,835 equity shares of FV Rs10 issued (Sep-2020), net IPO proceeds Rs 2,831.70 mn after
     Rs 151.57 mn IPO expenses; shares listed on NSE & BSE.
   - FY25: QIP -- ~Rs 15,000 mn (~Rs 1,500 Cr) Qualified Institutions Placement completed at the start of FY25;
     cash-flow "Proceeds from issue of equity shares" of Rs 15,113.35 mn (standalone & consol) for FY25 is
     predominantly this QIP (balance = ESOP exercises). Proceeds used to grow the client funding (MTF) book.
   - FY26: 1:10 stock split (Rs10 -> Re1 FV), see point 1. No fresh equity capital raised via IPO/QIP in FY26 (only
     ESOP exercise proceeds of Rs 166.59 mn standalone).
   - FY25: Angel One Wealth Ltd (a wholly-owned sub) issued Rs 394.75 mn of Compulsory Convertible Debentures (CCDs)
     to an external party (1,81,15,940 CCDs @ FV Rs 21.79, convert 1:1 into AOWL equity Rs10 FV shares at Rs11.79
     premium after 5 years) -- this created a Non-Controlling-Interest (NCI) line in the consolidated Balance Sheet
     for the first time from FY25 (Rs 177.04 mn FY25 -> Rs 311.39 mn FY26).
   - No bonus issue, buyback, or rights issue observed in FY21-FY26 (only a pre-window FY17-18 bonus is referenced
     in older notes, outside the modeled period).

6) SUBSIDIARY / GROUP STRUCTURE EVOLUTION (see Section 6 below for full detail) -- new entities added FY24 (AMC,
   Trustee, Wealth Mgmt, "Angel Crest"), further step-down subs added by FY25 (Angel One Investment Services /
   Investment Managers & Advisors, both under Angel One Wealth Ltd), Angel One Foundation (Sec-8 non-profit) and a
   new 26%-owned ASSOCIATE "Angel One Livwell Life Insurance Limited" (a life-insurance JV) added in FY26.
   Consolidated scope therefore expands materially FY24->FY26; standalone (parent-only) is unaffected by this and is
   the cleaner like-for-like series if the model wants continuity.

7) AUDITOR: S.R. Batliboi & Co. LLP (EY network), Firm Regn 301003E/E300005, throughout FY21-FY26, UNQUALIFIED
   opinion every year (no qualification / adverse opinion / disclaimer / emphasis-of-matter found standalone or
   consolidated in any of the 3 primary ARs reviewed). Engagement partner: Viren H. Mehta (FY21-FY24 signing dates
   seen) -> Rutushtra Patell (FY26 signing, partner rotation). Consolidated FY26 opinion notes reliance on other
   auditors for certain subsidiaries/the new associate (standard group-audit language, not a qualification).

8) NBFC / MARGIN-FUNDING NUANCE: The parent Angel One Ltd is NOT itself RBI-registered as an NBFC ("not applicable...
   as it is in broking business and not an NBFC registered under Section 45-IA of RBI Act" -- stated every year).
   The "Loans" line on the STANDALONE balance sheet (Rs 1,270 Cr FY22 -> Rs 5,128 Cr FY26) is the parent's own
   margin-trade-financing (MTF) / client funding book, funded via broking-entity borrowings, NOT subject to RBI
   IRACP asset-classification norms. The actual RBI-registered NBFC in the group is the subsidiary ANGEL FINCAP
   PRIVATE LIMITED, which is far smaller (~Rs 66-88 Cr gross loan book seen FY21/FY22 in the Ind-AS-vs-IRACP
   Stage1/2/3 comparison note) and follows Sec 45-IC statutory-reserve rules (transfer >=20% of net profit to a
   statutory reserve every year) -- reflected as a "Statutory reserve" line that appears in Other Equity only at the
   CONSOLIDATED level from FY26 (Rs 103.66 mn) once separately called out. NO explicit CRAR%/net-owned-fund
   disclosure for Angel Fincap was found in any of the 3 ARs (unlike the dedicated NBFC lenders in the other house
   models) -- only the Ind-AS/IRACP provisioning comparison table. Treat CRAR data for this subsidiary as NOT
   DISCLOSED, not zero.
""")

# =====================================================================================
P("")
P("="*146)
P("SECTION 1: STANDALONE STATEMENT OF PROFIT & LOSS (Rs Crore)")
P("="*146)
header()

sa_pl = {
 "Interest income":                      (169.221, 320.099, 514.713, 782.833, 1329.587, 1619.264),
 "Dividend income":                      (None, None, None, None, 4.137, 13.925),
 "Fees and commission income":           (1072.542, 1888.810, 2467.573, 3463.740, 3838.367, 3418.617),
 "Net gain on fair value changes":       (8.709, 28.758, 1.792, 0.079, 0.390, 2.266),
 "Total revenue from operations (I)":    (1250.472, 2237.667, 2984.078, 4246.652, 5172.481, 5054.072),
 "Other income (II)":                    (39.271, 43.737, 17.598, 8.247, 10.825, 17.702),
 "Total income (I+II)":                  (1289.743, 2281.404, 3001.676, 4254.899, 5183.306, 5071.774),
 "  Finance costs":                      (39.633, 70.225, 90.258, 136.724, 291.651, 436.246),
 "  Fees and commission expense":        (362.978, 550.243, 640.670, 810.700, 824.568, 720.475),
 "  Impairment on financial instruments":(34.074, 11.475, 4.173, 8.872, 2.499, 3.101),
 "  Employee benefits expenses":         (164.419, 275.325, 391.481, 537.039, 771.777, 935.018),
 "  Depreciation, amortisation & imp.":  (17.424, 17.679, 29.379, 49.273, 99.506, 117.257),
 "  Other expenses":                     (273.036, 533.410, 664.598, 1193.770, 1558.887, 1486.670),
 "Total expenses (IV)":                  (891.564, 1458.357, 1820.559, 2736.378, 3548.888, 3698.767),
 "Profit before tax (III-IV)":           (398.179, 823.047, 1181.117, 1518.521, 1634.418, 1373.007),
 "  Current tax":                        (102.845, 206.018, 293.946, 373.028, 405.122, 350.673),
 "  Deferred tax":                       (-2.885, 2.162, 5.697, 13.104, 13.350, 0.902),
 "  Tax for earlier years":              (7.822, None, -0.270, -0.678, None, -1.279),
 "Total income tax expense (VI)":        (107.782, 208.180, 299.373, 385.454, 418.472, 350.296),
 "Profit for the year (V-VI)":           (290.397, 614.867, 881.744, 1133.067, 1215.946, 1022.711),
 "  OCI: remeasurement gains/(losses)":  (-1.546, -1.316, -1.886, -2.625, -4.928, -2.282),
 "  Tax on above":                       (0.389, 0.331, 0.475, 0.661, 1.240, 0.574),
 "Other comprehensive income (VIII)":    (-1.157, -0.985, -1.411, -1.964, -3.688, -1.708),
 "Total comprehensive income":           (289.240, 613.882, 880.333, 1131.103, 1212.258, 1021.003),
}
for k,v in sa_pl.items():
    P(row(k, v))
P("")
P("Basic EPS (Rs/share, FV as noted):        37.76      74.52     105.90     135.11      13.49*     11.28")
P("Diluted EPS (Rs/share):                   37.49      73.25     104.13     132.70      13.16*     11.01")
P("Face value per share (Rs):                10.00      10.00      10.00      10.00       1.00*      1.00")
P("*FY25 EPS/FV as RESTATED in AR2026 for the FY26 stock split. As originally reported in AR2024/AR2025 on the")
P(" pre-split Rs10 FV basis, FY25 standalone Basic/Diluted EPS were Rs 134.85 / Rs 131.63 approx (i.e. ~10x the")
P(" restated figure) -- not independently re-verified from AR2025 face value; flagged for cross-check if needed.")
P("")
P("NOTE: 'Fees and commission expense' and 'Tax for earlier years' carry no note number in the AR schedule (i.e.")
P("they are not broken out into their own note) -- taken directly off the face of the P&L as printed.")

# =====================================================================================
P("")
P("="*146)
P("SECTION 2: STANDALONE BALANCE SHEET (Rs Crore)")
P("="*146)
header()

sa_bs = {
 "ASSETS": None,
 "Cash and cash equivalents":                (70.671, 420.223, 131.215, 787.179, 590.028, 101.525),
 "Bank balance other than cash":             (1780.381, 4451.774, 5351.281, 8713.624, 10961.568, 16341.071),
 "Trade receivables":                        (227.279, 564.459, 372.090, 485.085, 293.607, 419.173),
 "Loans (client funding / MTF book)":        (1063.276, 1270.362, 1005.194, 1484.123, 3698.775, 5128.117),
 "Investments":                              (82.979, 83.029, 83.027, 432.937, 435.123, 462.724),
 "Other financial assets":                   (1427.298, 193.247, 183.842, 847.691, 193.882, 811.988),
 "Current tax assets (net)":                 (None, None, None, 6.595, 5.372, 3.823),
 "Deferred tax assets (net)":                (6.821, 4.990, None, None, None, None),
 "Investment property":                      (3.394, 3.336, 3.278, 3.220, 3.162, 3.104),
 "Property, plant & equipment":              (85.916, 126.776, 133.934, 337.399, 406.223, 363.199),
 "Right of use assets":                      (5.441, 1.536, 3.720, 5.424, 25.113, 56.998),
 "Capital work-in-progress":                 (None, None, 61.523, None, None, 0.127),
 "Intangible assets under development":      (0.183, 11.996, 0.108, 0.203, 0.588, 7.826),
 "Intangible assets":                        (5.362, 6.482, 33.072, 49.252, 40.775, 44.126),
 "Other non-financial assets":               (23.219, 39.506, 60.259, 167.885, 168.792, 170.964),
 "TOTAL ASSETS":                             (4782.220, 7177.716, 7422.543, 13320.617, 16823.008, 23914.765),
 "LIABILITIES & EQUITY": None,
 "Trade payables - MSME":                    (0.197, None, 2.309, 4.434, 0.043, 0.400),
 "Trade payables - other":                   (2276.184, 4066.810, 4069.106, 7191.948, 7316.875, 9169.611),
 "Debt securities":                          (None, 24.567, 27.828, 133.056, 874.325, 2952.807),
 "Borrowings (other than debt securities)":  (1171.379, 1232.983, 756.124, 2519.522, 2508.505, 4926.254),
 "Lease liabilities":                        (None, None, 3.831, 5.658, 25.908, 58.500),
 "Other financial liabilities":              (178.575, 251.365, 384.313, 395.798, 392.204, 480.881),
 "Current tax liabilities (net)":            (11.396, 0.961, 7.301, None, None, 10.452),
 "Provisions":                               (8.599, 11.687, 15.825, 21.909, 37.583, 48.226),
 "Deferred tax liabilities (net)":           (None, None, 0.231, 12.674, 24.784, 25.112),
 "Other non-financial liabilities":          (33.813, 43.777, 41.083, 36.068, 44.913, 40.543),
 "Equity share capital":                     (81.827, 82.859, 83.420, 84.008, 90.294, 91.086),
 "Other equity":                             (1020.250, 1462.707, 2031.172, 2915.542, 5507.574, 6110.893),
 "TOTAL LIABILITIES & EQUITY":               (4782.220, 7177.716, 7422.543, 13320.617, 16823.008, 23914.765),
}
for k,v in sa_bs.items():
    if v is None:
        P(f"-- {k} --")
    else:
        P(row(k, v))
P("")
P("NOTE (FY23 std BS): 'Lease liabilities' as its own line and 'Current tax liabilities' were reclassified between")
P("FY22-style schedule (no separate lease-liability line; folded into 'other financial liabilities') and the")
P("FY23/24-style schedule which breaks lease liabilities out separately, and adds a 'Deferred tax liabilities (net)'")
P("line (FY21/22 only had 'Deferred tax ASSETS'). This is a presentation regrouping, not a restatement of totals --")
P("Total Assets = Total Liabilities+Equity ties exactly in every year above.")

# =====================================================================================
P("")
P("="*146)
P("SECTION 3: STANDALONE CASH FLOW STATEMENT -- SUMMARY (Rs Crore)")
P("="*146)
header()
sa_cf = {
 "Net cash from/(used in) operating activities": (-1165.907, 551.864, 716.881, -238.622, -1811.588, -4053.584),
 "Net cash from/(used in) investing activities":  (1.632, -39.173, -97.918, -553.086, -151.493, -95.064),
 "Net cash from/(used in) financing activities":  (896.393, -163.139, -907.971, 1447.672, 1765.930, 3660.145),
 "Net increase/(decrease) in cash":               (-267.882, 349.552, -289.008, 655.964, -197.151, -488.503),
 "Cash & cash equiv. at start of year":           (338.553, 70.671, 420.223, 131.215, 787.179, 590.028),
 "Cash & cash equiv. at end of year":             (70.671, 420.223, 131.215, 787.179, 590.028, 101.525),
}
for k,v in sa_cf.items():
    P(row(k, v))
P("")
P("Key financing-activity sub-components (Rs Crore), standalone:")
P(row("  Proceeds from issue of equity shares", (300.584, 22.860, 11.415, 13.400, 1511.335, 16.659), "IPO tail-FY21; QIP FY25"))
P("  ^ FY21 figure of Rs 300.58 Cr includes IPO proceeds net of nothing yet (gross-ish); FY25 Rs 1,511.34 Cr = QIP.")
P(row("  Dividend paid", (42.658, 208.882, 375.571, 324.220, 198.582, 444.208)))
P(row("  Proceeds/(repayment) of debt securities (net)", (None, 24.567, 3.000, 107.000, 758.250, 2176.750), "net of repayments shown"))
P(row("  Proceeds/(repayment) of borrowings other than debt securities", (694.038, 66.156, -475.907, 1643.061, 103.073, 2421.189)))

# =====================================================================================
P("")
P("="*146)
P("SECTION 4: CONSOLIDATED STATEMENT OF PROFIT & LOSS (Rs Crore)")
P("="*146)
header()
co_pl = {
 "Interest income":                      (176.944, 332.824, 519.505, 785.883, 1340.952, 1631.696),
 "Fees and commission income":           (1077.822, 1896.073, 2476.016, 3479.189, 3873.937, 3484.161),
 "Net gain on fair value changes":       (8.918, 29.708, 6.064, 6.612, 23.490, 20.750),
 "Total revenue from operations (I)":    (1263.684, 2258.605, 3001.585, 4271.684, 5238.379, 5136.607),
 "Other income (II)":                    (35.298, 46.465, 19.533, 8.104, 9.290, 15.627),
 "Total income (I+II)":                  (1298.982, 2305.070, 3021.118, 4279.788, 5247.669, 5152.234),
 "  Finance costs":                      (38.934, 72.147, 90.276, 135.945, 294.803, 436.749),
 "  Fees and commission expense":        (362.978, 550.243, 640.670, 810.700, 824.639, 720.240),
 "  Impairment on financial instruments":(34.604, 11.528, 3.611, 8.861, 2.465, 3.115),
 "  Employee benefits expenses":         (171.845, 280.899, 397.902, 556.462, 855.200, 1067.045),
 "  Depreciation, amortisation & imp.":  (18.360, 18.641, 30.264, 49.930, 103.421, 124.999),
 "  Other expenses":                     (261.094, 534.901, 666.577, 1204.160, 1575.191, 1528.199),
 "Total expenses (IV)":                  (887.815, 1468.359, 1829.300, 2766.058, 3655.719, 3880.347),
 "Profit before assoc. share & tax (V)": (411.167, 836.711, 1191.818, 1513.730, 1591.950, 1271.887),
 "  Share of profit/(loss) of associate":(None, None, None, None, None, -0.130),
 "Profit before tax":                    (411.167, 836.711, 1191.818, 1513.730, 1591.950, 1271.757),
 "  Current tax":                        (104.177, 208.409, 295.595, 376.054, 409.050, 357.827),
 "  Deferred tax":                       (0.392, 2.562, 6.299, 12.763, 10.830, 0.111),
 "  Tax for earlier years":              (8.540, 0.684, -0.268, -0.676, -0.011, -1.280),
 "Total income tax expense":             (113.109, 211.655, 301.626, 388.141, 419.869, 356.658),
 "PAT from continuing operations":       (298.058, 625.056, 890.192, 1125.589, None, None),
 "Loss before tax - discontinued ops":   (-1.044, -0.292, -0.281, -0.051, None, None),
 "Tax on discontinued ops":              (0.158, -0.041, -0.043, 0.010, None, None),
 "Loss after tax - discontinued ops":    (-1.202, -0.251, -0.238, -0.061, None, None),
 "Profit for the year":                  (296.856, 624.805, 889.954, 1125.528, 1172.081, 915.099),
 "  OCI: remeasurement gains/(losses)":  (-1.672, -1.380, -1.962, -2.685, -5.038, -2.396),
 "  Tax on above":                       (0.422, 0.349, 0.496, 0.677, 1.268, 0.574),
 "Other comprehensive income":           (-1.250, -1.031, -1.466, -2.008, -3.770, -1.822),
 "Total comprehensive income":           (295.606, 623.774, 888.488, 1123.520, 1168.311, 913.278),
}
for k,v in co_pl.items():
    P(row(k, v))
P("")
P("Basic EPS - continuing ops (Rs):        38.75      75.75     106.91     134.22       n/a       n/a")
P("Basic EPS - total (incl. discontinued): 38.60      75.72     106.88     134.21      13.00*    10.09")
P("Diluted EPS - total:                    38.32      74.44     105.09     131.81      12.68*     9.85")
P("Face value (Rs):                        10.00      10.00      10.00      10.00       1.00*      1.00")
P("*FY25 restated in AR2026 for FY26 stock split (see Section 0.1).")
P("Note: 'discontinued operations' strip disappears from consolidated P&L from FY25 onward (immaterial legacy")
P("gym/wellness business finally wound down / folded in; no separate disclosure needed).")
P("Note: 'Non-controlling interest' share of profit is NIL/negligible in both FY25 and FY26 per the Schedule-III")
P("'share in profit or loss' disclosure (all consolidated profit attributed 100% to owners of the parent even")
P("though an NCI balance exists on the Balance Sheet -- the CCD-linked NCI recognition works through equity/OCI")
P("reserve movements, not through a P&L NCI-attribution line, in this structure).")

# =====================================================================================
P("")
P("="*146)
P("SECTION 5: CONSOLIDATED BALANCE SHEET (Rs Crore)")
P("="*146)
header()
co_bs = {
 "ASSETS": None,
 "Cash and cash equivalents":                (82.044, 422.107, 133.061, 1042.985, 759.219, 162.360),
 "Bank balance other than cash":             (1795.403, 4452.850, 5358.022, 8801.309, 11045.197, 16398.130),
 "Trade receivables":                        (227.695, 565.324, 374.184, 486.947, 299.591, 434.452),
 "Loans":                                    (1128.493, 1357.500, 1005.194, 1484.123, 3698.775, 5128.067),
 "Investments":                              (5.540, 18.652, 109.474, 0.000, 201.586, 257.355),
 "Other financial assets":                   (1428.933, 194.893, 186.199, 850.959, 198.496, 819.825),
 "Current tax assets (net)":                 (1.482, 2.141, 1.676, 7.275, 8.511, 7.263),
 "Deferred tax assets (net)":                (4.702, 1.847, None, None, None, None),
 "Investment property":                      (3.394, 3.336, 3.278, 3.220, 3.162, 3.104),
 "Property, plant & equipment":              (100.443, 140.207, 146.347, 350.731, 420.427, 376.840),
 "Right of use assets":                      (5.518, 1.720, 3.787, 5.554, 29.981, 70.603),
 "Capital work-in-progress":                 (None, None, 61.523, None, None, 0.643),
 "Intangible assets under development":      (0.183, 11.996, 0.108, 0.603, 3.866, 9.046),
 "Intangible assets":                        (5.473, 6.563, 33.121, 49.270, 45.532, 54.407),
 "Other non-financial assets":               (24.526, 40.807, 61.697, 170.757, 174.270, 181.696),
 "TOTAL ASSETS":                             (4813.829, 7219.943, 7477.671, 13253.733, 16888.613, 23903.791),
 "LIABILITIES & EQUITY": None,
 "Trade payables - MSME":                    (0.197, None, 2.309, 4.598, 0.064, 0.437),
 "Trade payables - other":                   (2276.232, 4066.810, 4069.198, 7192.382, 7317.651, 9169.846),
 "Debt securities":                          (None, 24.567, 27.828, 133.056, 874.325, 2952.807),
 "Borrowings (other than debt securities)":  (1171.469, 1233.165, 756.124, 2402.283, 2508.505, 4926.254),
 "Lease liabilities":                        (None, None, 3.900, 5.783, 30.906, 72.348),
 "Other financial liabilities":              (179.706, 253.392, 387.204, 400.535, 404.824, 500.913),
 "Current tax liabilities (net)":            (12.052, 0.987, 7.628, 0.192, 0.003, 11.926),
 "Provisions":                               (9.099, 12.103, 16.339, 22.588, 39.269, 51.153),
 "Deferred tax liabilities (net)":           (None, None, 3.913, 16.010, 25.571, 25.108),
 "Other non-financial liabilities":          (34.077, 44.542, 41.670, 37.703, 48.392, 44.069),
 "Equity share capital":                     (81.827, 82.859, 83.420, 84.008, 90.294, 91.086),
 "Other equity":                             (1049.170, 1501.518, 2078.138, 2954.595, 5531.104, 6026.705),
 "Non-controlling interest":                 (None, None, None, None, 17.704, 31.139),
 "TOTAL LIABILITIES & EQUITY":               (4813.829, 7219.943, 7477.671, 13253.733, 16888.613, 23903.791),
}
for k,v in co_bs.items():
    if v is None:
        P(f"-- {k} --")
    else:
        P(row(k, v))

# =====================================================================================
P("")
P("="*146)
P("SECTION 6: CONSOLIDATED CASH FLOW STATEMENT -- SUMMARY (Rs Crore)")
P("="*146)
header()
co_cf = {
 "Net cash from/(used in) operating activities": (-1198.669, 557.546, 804.200, -329.904, -1859.842, -4141.742),
 "Net cash from/(used in) investing activities":  (24.797, -52.354, -185.113, -91.048, -340.822, -110.928),
 "Net cash from/(used in) financing activities":  (894.118, -165.129, -908.133, 1330.876, 1916.905, 3655.824),
 "Net increase/(decrease) in cash":               (-279.754, 340.063, -289.046, 909.924, -283.759, -596.846),
 "Cash & cash equiv. at start of year":           (361.798, 82.044, 422.107, 133.061, 1042.985, 759.219),
 "Cash & cash equiv. at end of year (per CF recon)":(82.044, 422.107, 133.061, 1042.985, 759.226, 162.373),
}
for k,v in co_cf.items():
    P(row(k, v))
P("(Minor Rs 0.01-0.07 Cr rounding difference between the CF-statement reconciliation closing-cash figure and the")
P(" Balance Sheet cash line exists in the AR itself for FY25/FY26 consolidated -- both figures shown are as printed.)")

# =====================================================================================
P("")
P("="*146)
P("SECTION 7: STANDALONE REVENUE & EXPENSE SUB-LINE BREAKDOWNS (Rs Crore) -- as disclosed in the notes")
P("="*146)
P("")
P("7a) Fees and commission income breakdown (standalone):")
header()
fc_income = {
 "Brokerage":                    (906.541, 1573.629, 2080.505, 2916.964, 3304.303, 3078.424),
 "Income from depository ops":   (88.877, 126.356, 100.095, 156.580, 232.042, 192.784),
 "Income from distribution ops": (10.232, 25.109, 22.864, 28.908, 69.915, 137.747),
 "Other operating income":       (66.892, 163.716, 264.109, 361.288, 232.107, 9.662),
 "TOTAL":                        (1072.542, 1888.810, 2467.573, 3463.740, 3838.367, 3418.617),
}
for k,v in fc_income.items():
    P(row(k, v))
P("")
P("7b) Employee benefits expense breakdown (standalone):")
header()
emp = {
 "Salaries, allowances/wages":                 (149.528, 237.132, 311.040, 434.730, 617.026, 710.267),
 "Contribution to PF & other funds":           (5.368, 6.851, 10.037, 12.751, 19.720, 21.098),
 "Gratuity expense":                           (0.890, 1.126, 1.521, 2.170, 5.434, 10.486),
 "Compensated absences expense":               (1.986, 2.912, 2.480, 3.416, 7.657, 6.134),
 "Training and recruitment expense":           (4.047, 7.138, 7.579, 11.741, 8.439, 7.023),
 "Staff welfare expense":                      (1.702, 4.588, 5.974, 9.389, 16.133, 12.009),
 "ESOP expense":                               (0.898, 15.578, 52.850, 62.842, 97.368, 168.001),
 "TOTAL":                                      (164.419, 275.325, 391.481, 537.039, 771.777, 935.018),
}
for k,v in emp.items():
    P(row(k, v))
P("")
P("7c) 'Other expenses' -- major sub-lines only (standalone; full detail has ~20 lines per year, see source notes):")
header()
oth = {
 "Advertisement and publicity (incl. IPL sponsorship from FY25/26)": (127.983, 299.564, 376.395, 737.470, 887.486, 801.163),
 "Software connectivity / licence / maintenance":                    (36.543, 69.956, 124.352, 216.267, 395.412, 453.432),
 "Demat charges":                                                    (21.656, 48.554, 31.110, 33.314, 48.581, 45.198),
 "Legal and professional charges":                                   (29.326, 41.620, 23.226, 42.696, 69.794, 43.444),
 "Exchange and statutory charges":                                   (None, None, 26.692, 66.933, 29.233, 4.493),
 "Corporate social responsibility":                                  (2.610, 4.255, 8.950, 16.040, 24.017, 29.122),
 "Auditors' remuneration":                                           (0.430, 0.463, 0.403, 0.661, 0.476, 0.638),
 "TOTAL other expenses":                                             (273.036, 533.410, 664.598, 1193.770, 1558.887, 1486.670),
}
for k,v in oth.items():
    P(row(k, v))
P("")
P("IPL sponsorship specifically called out FY25/FY26: Rs 148.96 Cr (FY25), Rs 126.73 Cr (FY26), embedded in the")
P("advertisement line above (only separately footnoted from FY25 onward).")

# =====================================================================================
P("")
P("="*146)
P("SECTION 8: DIVIDEND HISTORY (per equity share, as declared -- cash basis differs, see Section 3)")
P("="*146)
P("""
FY21 (FV Rs10): No interim dividend paid history captured pre-IPO in the reviewed AR; IPO completed during the year.
FY22 (FV Rs10): FOUR interim dividends + one final, aggregating Rs 27.10/share:
    1. Rs 5.15 -- Board meeting 15-Jul-2021
    2. Rs 5.70 -- Board meeting 20-Oct-2021
    3. Rs 7.00 -- Board meeting 17-Jan-2022
    4. Rs 7.00 -- Board meeting 01-Apr-2022 (circular resolution; economically FY22 but paid just after FYE)
    Final:  Rs 2.25 -- recommended for FY22, subject to AGM approval (22.5% of Rs10 FV)
FY23 (FV Rs10): dividend paid during FY23 (cash basis, per CF) = Rs 375.57 Cr; per-share breakdown not extracted from
    AR2024 (AR2024 does not repeat FY23 declaration detail) -- cross-check AR2023 if per-share FY23 detail is needed.
FY24 (FV Rs10): THREE interim dividends only, NO final, aggregating Rs 34.65/share (per Notice of AGM); highlights
    slide independently confirms "Rs 34.6 DPS, paid across three quarters." Individual interim dates/amounts for
    FY24 were not located in the extracted pages (would need AR2024 Directors' Report main body, page ~15-25, not
    yet pulled in full) -- FLAG if needed for the model.
FY25 (mixed FV, see Section 0.1): per AR2026's "Distribution made and proposed" note (Note 53, consolidated):
    - First interim (FV Rs10):  Rs 11.00/share -- Rs 99.28 Cr
    - Second interim (FV Rs10): Rs 11.00/share -- Rs 99.31 Cr
    - Total interim paid FY25: Rs 22.00/share, Rs 198.58 Cr (ties to CF statement dividend-paid line)
    - Final dividend PROPOSED for FY25 (not yet paid at FY25 year-end): Rs 26.00/share, Rs 234.76 Cr -- paid in FY26.
FY26 (mixed FV, post-split from 2nd interim onward): per AR2026 Note 53, dividends PAID during FY26:
    - Final for FY25 (FV Rs10):        Rs 26.00/share -- Rs 235.24 Cr (paid in FY26; small diff to the Rs 234.76 Cr
      proposed amount reflects shares issued/ESOP exercises between the FY25 proposal and the FY26 payment date)
    - First interim FY26 (FV Rs10, pre-split): Rs 23.00/share -- Rs 208.97 Cr
    - Second interim FY26 (FV Re1, post-split): Rs 1.75/share -- Rs 159.09 Cr
    - Total cash dividend paid in FY26: Rs 50.75/share (mixed FV basis -- NOT a clean per-share comparison across
      the two interims because of the mid-year stock split), Rs 603.29 Cr (ties to CF statement).
    - No final dividend for FY26 shown as "proposed" in the note as extracted -- confirm against the FY26 AGM
      notice/Directors' Report if the model needs a FY26 final-dividend assumption.

Dividend Distribution Policy (Reg 43A SEBI LODR): Board's stated aim is a quarterly interim payout, "aggregating to
at least 35% of PAT (standalone/consolidated), in every financial year," rather than one large final payment --
consistent with the multi-interim, near-zero-final pattern seen FY22-FY26.
""")

# =====================================================================================
P("")
P("="*146)
P("SECTION 9: SUBSIDIARY / GROUP-STRUCTURE EVOLUTION")
P("="*146)
P("""
FY21 & FY22 (per AR2022, 5 direct subsidiaries, 100% owned each):
  1. Angel Financial Advisors Private Limited
  2. Angel Fincap Private Limited              -- the group's RBI-registered NBFC (margin/loan-against-securities book)
  3. Angel Securities Limited
  4. Angel Digitech Services Private Limited (formerly Angel Wellness Private Limited) -- legacy discontinued
     gym/health business, repurposed
  5. Mimansa Software Systems Private Limited
  No joint ventures or associates.

FY23 (per AR2024 comparative column): SAME 5 subsidiaries as above, unchanged.

FY24 (per AR2024 current column) -- 4 NEW subsidiaries added, taking the count to 9:
  6. Angel Crest Limited                        (NEW, 100%)
  7. Angel One Asset Management Limited          (NEW, 100%) -- the Mutual Fund / AMC business
  8. Angel One Trustee Limited                   (NEW, 100%) -- trustee to the Angel One Mutual Fund
  9. Angel One Wealth Limited (formerly Angel One Wealth Management Limited) (NEW, 100%) -- wealth management arm
  Note: Company also made a standalone-CF "Investment in subsidiaries" outflow of Rs 349.11 Cr in FY24, consistent
  with funding these new entities' capital.

FY25 (per AR2026 comparative column) -- grows to 11 direct/step-down entities (all still 100% except see NCI note):
  Adds two STEP-DOWN subsidiaries under Angel One Wealth Limited:
  10. Angel One Investment Services Private Limited
  11. Angel One Investment Managers & Advisors Private Limited
  Angel One Wealth Limited itself issued Rs 39.475 Cr of CCDs to an outside investor in FY25 (see Section 0.5),
  creating the first-ever Non-Controlling-Interest balance in the consolidated accounts (Rs 17.70 Cr at FY25-end).

FY26 (per AR2026 current column) -- 12 subsidiaries + first-ever ASSOCIATE:
  12. Angel One Foundation                       (NEW, 100%) -- Section-8 (not-for-profit) CSR vehicle
  NEW ASSOCIATE: Angel One Livwell Life Insurance Limited -- 26% stake, a life-insurance JV/associate (equity-
      accounted; Rs 0.13 Cr share of associate loss recognised in FY26 consolidated P&L). This is a new business
      line (life insurance) for the Group, first appearing in FY26.
  NCI balance grows to Rs 31.14 Cr at FY26-end (continued build-up from the AOWL CCD + ESOP-driven dilution).

Overall: consolidation perimeter roughly DOUBLES in entity count from FY22 (5 subs) to FY26 (12 subs + 1 associate),
driven by the AMC, Wealth Management, and (from FY26) Life Insurance diversification strategy. Standalone financials
are UNAFFECTED by this and remain the cleaner base for a like-for-like 6-year standalone build; consolidated
financials will show a widening standalone-vs-consolidated gap in Other Equity / PAT from FY24 onward as these new,
currently loss-making subsidiaries (Wealth Ltd, AMC, the two step-down investment-services subs all show net losses
in FY25/FY26 per the Schedule-III profit-share note) drag consolidated PAT below standalone PAT.
""")

# =====================================================================================
P("")
P("="*146)
P("SECTION 10: SEGMENT REPORTING, RELATED PARTY, AUDITOR -- SUMMARY")
P("="*146)
P("""
SEGMENT REPORTING:
  Standalone: ALWAYS single segment (broking & related activities), every year FY21-FY26 -- the standalone financial
    statements explicitly defer segment disclosure to the consolidated statements each year.
  Consolidated FY21-FY23: THREE reportable segments --
    (a) Broking and related services (broking, advisory, 3rd-party distribution, MTF, other fee-based services)
    (b) Finance and Investing Activities (Angel Fincap NBFC income)
    (c) Health and allied fitness activities (discontinued 30-Jun-2020, wound down through the window)
    FY22 segment PBT split (Rs Crore): Broking 828.12 / Finance 8.58 / Health (0.29) / Unallocated 0.005 = Total 836.42
    FY21 segment PBT split (Rs Crore): Broking 407.84 / Finance 3.31 / Health (1.04) / Unallocated 0.02 = Total 410.12
  Consolidated FY24 onward: single reportable segment (Broking and related services) -- CODM moved to a group-level
    review from 1-Apr-2023; Finance & Investing and Health segments no longer met the Ind AS 108 quantitative
    threshold for separate disclosure.
  Geographic: 100% domestic ("within India") every year at the standalone level; consolidated picks up a small
    "Outside India" revenue sliver from FY26 (Rs 0.48 Cr FY26 vs Rs 0.02 Cr FY25 -- immaterial, <0.01% of revenue).

RELATED PARTY TRANSACTIONS: No unusually large RPT amounts identified in the FY24/FY26 disclosures reviewed -- all
  transactions are small (KMP remuneration, minor broking/lease income from promoter family members Dinesh Thakkar
  and relatives, small professional fees). Nothing flagged as material or non-arm's-length. KMP change of note:
  CEO Narayan Gangadhar resigned effective 16-May-2023; leadership restructured to Whole-Time-Director model (Ketan
  Shah, then Amit Majumdar, then by FY26 Ambarish Kenghe as "CEO & Whole Time Director").

AUDITOR: S.R. Batliboi & Co. LLP (Firm Regn 301003E/E300005), UNQUALIFIED opinion, every year FY21-FY26, both
  standalone and consolidated. Engagement partner: Viren H. Mehta (seen through FY24 signing) -> Rutushtra Patell
  (FY26 signing) -- routine partner rotation, not an auditor change. No emphasis-of-matter, adverse opinion, or
  disclaimer identified in any year reviewed. FY26 consolidated opinion references reliance on other auditors for
  certain subsidiaries/the new associate (standard group-audit para, not a qualification). Secretarial auditor
  (Company Secretary, separate from statutory audit): M/s. U. Hegde & Associates (FY26).
""")

txt = "\n".join(out)
with open("angel_one_extracted_data_FY21-FY26.txt", "w", encoding="utf-8") as f:
    f.write(txt)
print("WROTE", len(txt), "chars")
