import copy, docx
src = r"D:\AI Work\Result Update\Q2FY27 Result Update\NBFCs\Home First Finance Company India Ltd\Home First Finance Q2FY27 Concall Key Takeaways.docx"
out = r"D:\AI Work\Result Update\Q2FY27 Result Update\NBFCs\HUDCO\HUDCO Q2FY27 Concall Key Takeaways.docx"
d = docx.Document(src)
P = d.paragraphs
title = "Key Takeaways \u2013 HUDCO Q2FY27 Management Concall"
head = ("PAT up 28.3% YoY to \u20b9911 Cr in Q2 (H1 +31.5% to \u20b91,762 Cr; H1 RoA 1.95%, RoE 15.35%) on a 28.7% larger loan book and "
        "37% higher H1 disbursements; management reiterated a \u20b92 lakh Cr book by March 2027, ~2% spread, at least 3% NIM, ~21% tax "
        "and negative credit cost for one to two more years.")
bul = [
 ("Growth \u2013 \u20b92 lakh Cr book by March, \u20b965,000 Cr disbursement target:",
  " The loan book is \u20b91.86 lakh Cr (+29% YoY). H1 disbursements were \u20b935,372 Cr (+37%; Q2 \u20b918,995 Cr) and H1 sanctions "
  "\u20b91.05 lakh Cr. The internal FY27 disbursement target of \u20b965,000 Cr leaves ~\u20b930,000 Cr for H2; it moves with project "
  "progress and management sees no reason to cut it. Sanctions run at ~\u20b91 lakh Cr per half-year against a \u20b93\u20134 lakh Cr "
  "pipeline that converts over three to five years; the \u20b93 lakh Cr loan book by 2030 set two years ago remains the working "
  "target, sized so that ratios are not disturbed."),
 ("Margins \u2013 ~2% spread and 3% NIM, yields to rise:",
  " Excluding the \u20b920,000 Cr loan to the Government of India (EBR, only ~40 bp spread, running off by FY2028\u201329) spread is "
  "1.96% and NIM 2.93%; including it H1 spread is 1.76% and NIM 2.64%. Management expects the spread to be ~2% at year-end, "
  "with a temporary dip possible from reset timing, and said yields have bottomed: the MCLR was raised 15 bp (first rise in two "
  "years), ~\u20b920,000 Cr of loans reset in H1 on the one-year tranche-wise cycle, and some states are being moved to quarterly "
  "reset. The 15 bp transmission and the ECB benefit show up in Q3."),
 ("Funding \u2013 forex-swap window holds the cost line:",
  " Blended cost of funds is 7.07% in H1. About $2 bn has been raised under the RBI concessional forex-swap window at ~6.5\u20136.75%, "
  "fully hedged, with a little over $3 bn targeted before 31 December; roughly \u20b935,000 Cr of the \u20b91.65 lakh Cr borrowings "
  "will sit at ~6.75%. With bond yields near 8%, no bonds were raised in Q2 (\u20b92,200 Cr at ~7\u20137.25% in Q1); banks lend at "
  "~7.25%. No further FX translation loss is expected because ECBs are five-year, the swap-window borrowings are fully protected "
  "and the small FCNR(B) balance maturing in 2028 is hedged."),
 ("Asset quality \u2013 GNPA 0.71%, target of zero net NPA:",
  " GNPA is 0.71% and NNPA 0.04%. The residual ~\u20b91,200 Cr is mostly under NCLT / DRT, ~95% of it private-sector, with several "
  "mortgage-backed assets now worth far more than when lent 20\u201325 years ago; H1 recoveries were \u20b932 Cr and resolutions "
  "\u20b9359 Cr (FY26: \u20b9403 Cr and \u20b9660 Cr). With provision cover at ~95%, credit cost stays negative (net reversals) for "
  "one to two years."),
 ("Profitability, tax and returns:",
  " Q2 interest income was \u20b94,023 Cr (+25.8% YoY), NII \u20b91,167 Cr (+11.1%), PBT \u20b91,122 Cr (+17.6%) and PAT \u20b9911 Cr "
  "(+28.3%); Q2FY26 PAT was lower on a heavier tax charge. RoA is guided at 2.0\u20132.2%, which can dip in phases of accelerated "
  "growth; tax stays ~21%. CRAR was 32.55% (CET1 30.12%) at September against 39.4% in June as the book grew 7.5% in the quarter, "
  "and debt/equity was 7.16x."),
 ("PPP and non-sovereign lending \u2013 \u20b99,000 Cr sanctioned, first disbursement in Q3:",
  " Sanctions of ~\u20b99,000 Cr cover Dharavi slum redevelopment (documentation advanced; disbursement expected this quarter), a "
  "road project under HAM as part of a consortium and one renewable-energy project. Only investment-grade counterparties with a "
  "strong concession agreement or regulatory arrangement qualify, with third-party appraisal, project-management and trust-and-"
  "retention-account safeguards; there is no volume target for PPP."),
 ("Policy tailwinds \u2013 Urban Challenge Fund, PMAY 2.0, state counterpart funding:",
  " The \u20b91 lakh Cr Urban Challenge Fund (50% viability-gap support, matched by states and ~\u20b92 lakh Cr of private money), "
  "50-year interest-free SASCI loans to states and the 16th Finance Commission grants support urban projects. HUDCO has "
  "sanctioned ~\u20b958,000 Cr under PMAY (released ~\u20b948,000 Cr); PMAY-U 2.0 has sanctioned 20 lakh dwelling units against a "
  "40 lakh target this year, but financially strong states fund counterpart share through SDLs, so HUDCO lends mainly for ring "
  "roads, ports and airports. UiWIN, the urban-asset structuring window, is the capacity-building channel."),
 ("Regulation, assets and organisation:",
  " RBI placed HUDCO in the NBFC Upper Layer in August; the impact is more compliance and board approval for exposures beyond "
  "25% / 5% limits, which HUDCO does not approach, so no business impact is expected. Management is monetising ~1 lakh sq m of "
  "space over three years, strengthening regional offices for post-sanction monitoring, adding officers and setting up a "
  "strategic business group, and said it will keep guidance conservative."),
]
def settext(p, runs):
    # keep first run formatting for bold lead, second for body
    rs = p.runs
    for i, (t) in enumerate(runs):
        rs[i].text = t
    for r in rs[len(runs):]:
        r._element.getparent().remove(r._element)
P[0].runs[0].text = title
for r in P[0].runs[1:]: r._element.getparent().remove(r._element)
P[1].runs[0].text = head
for r in P[1].runs[1:]: r._element.getparent().remove(r._element)
tmpl = P[2]
body = P[2:]
# need len(bul) bullet paragraphs: reuse existing 8, remove extra if fewer
for i, (lead, txt) in enumerate(bul):
    p = body[i]
    assert len(p.runs) >= 2, i
    p.runs[0].text = lead
    p.runs[1].text = txt
    for r in p.runs[2:]: r._element.getparent().remove(r._element)
for p in body[len(bul):]:
    p._element.getparent().remove(p._element)
d.save(out)
print("saved", len(d.paragraphs))
