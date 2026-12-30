"""Speaker script for the CFHL institutional deck. notes(wb) returns one string per slide (15)."""
def notes(wb):
    SO, LT, P, I = wb["SOTP"], wb["Look-through"], wb["Parent"], wb["Inputs"]
    n = lambda x, d=0: f"{x:,.{d}f}"
    cmp_, fv, bear, bull = SO["C28"].value, SO["C27"].value, SO["B27"].value, SO["D27"].value
    sotp, disc = SO["C25"].value, SO["E26"].value
    mcap, stake = SO["B34"].value, SO["B35"].value
    pat = [LT[f"{c}16"].value for c in "CDEFG"]
    eps = [LT[f"{c}18"].value for c in "CDEFG"]
    cifc = [LT[f"{c}5"].value for c in "CDEFG"]
    ms = [LT[f"{c}9"].value for c in "CDEFG"]
    out, intr = I["B29"].value, P["E18"].value
    up = fv / cmp_ - 1
    cagr2 = (pat[2] / pat[0]) ** 0.5 - 1
    cc = (cifc[4] / cifc[0]) ** 0.25 - 1
    return [
# 1
f"""[About 1 minute] Good morning. Today's idea is Cholamandalam Financial Holdings, ticker CHOLAHLDNG. In one sentence: it is a listed holding company whose main asset is a 43.75% stake in Cholamandalam Investment and Finance, and you can buy that stake today for roughly 41 paise on the rupee.
Our base fair value is Rs {n(fv)} a share against Rs {n(cmp_,2)} today, an upside of {up*100:.0f}%. I want to be clear at the outset that this is an unrated idea for discussion. The fair value rests on a holding-company discount that we assume narrows from 61% to 50%, so the discussion today is mostly about that discount: why it exists, what it is worth, and what could close it.
I will take about 15 to 18 minutes: structure, earnings, valuation, risks, then questions.""",
# 2
f"""[About 2 minutes] Let me give you the whole story on one page, then we will go through the evidence.
The market values all of CFHL at Rs {n(mcap)} crore. The CIFC stake alone is worth Rs {n(stake)} crore at CIFC's market price. So CFHL trades at 41% of its main asset, and gets the insurance business and the rest for free.
Four numbers. The discount to SOTP value at market is {disc*100:.0f}%. SOTP value per share is Rs {n(sotp)}. Applying a 50% holding discount, which is wider than most Indian holding companies, gives Rs {n(fv)}. That is {up*100:.0f}% upside, with a bear case only {abs(bear/cmp_-1)*100:.0f}% below the current price.
Three supports for the idea: 96% of SOTP value is one listed stock, so the valuation is easy to anchor; attributable profit grows from Rs {n(pat[0])} crore in FY26 to Rs {n(pat[2])} crore in FY28E, a {cagr2*100:.0f}% two-year CAGR; and the downside case is shallow because the discount is already wide.
One thing I will flag early: the fair value deducts about Rs {n(out)} crore of borrowing, which assumes CFHL keeps its stake through CIFC's recent QIP. I will come back to that.""",
# 3
f"""[About 1.5 minutes] Here is what CFHL actually owns. It is a core investment company, a CIC-ND-SI, with 18.78 crore shares and a market cap of Rs {n(mcap)} crore.
Three holdings. First, 43.75% of Cholamandalam Investment and Finance, which was 43.48% at September after small issuances. It is listed, it lends across vehicles, home loans, SME and other segments, and the stake is worth Rs {n(stake)} crore at market. That is 96% of the SOTP value. Second, 60% of Chola MS General Insurance, an unlisted joint venture with Mitsui Sumitomo: FY26 gross premium of Rs 9,110 crore and profit of Rs 253 crore. Third, small items: 49.5% of the risk services joint venture, Rs 17 crore of strategic equity, and some parent cash.
The line at the bottom is the key to the discount. The promoter group controls CIFC, and CFHL's stake sits inside that control. Minority holders get a slice of the asset without a control premium. The next two slides explain why that matters.""",
# 4
f"""[About 1.5 minutes] This chart is the heart of the idea. The red bar is CFHL's market cap, Rs {n(mcap)} crore. The teal bar is the CIFC stake alone at CIFC's market price, Rs {n(stake)} crore, two and a half times larger. The navy bar is the full value of everything CFHL owns before any holding discount.
Put differently, if you subtract the CIFC stake from CFHL's market cap you get a negative number. The market is paying nothing for the insurance business and also marking down the CIFC stake.
On the right, why the market charges this. One asset: 96% of value is a single listed stock the market can price directly. Thin cash return: CFHL receives a flat Rs 74.6 crore a year, a dividend yield of about 0.1% on the stock. No control premium, as we said. And a weak second leg: Chola MS earned only Rs 8 crore in the first half of FY27.
These are real reasons. Our question is whether they justify 61%, and our answer is that they justify a wide discount but not this wide.""",
# 5
f"""[About 2 minutes] Let me elaborate on the discount, because it is the whole debate. There are four mechanisms, and the promoter group controls all of them.
One, no control premium. CFHL's CIFC stake is part of the group's control block. It is not for sale, so no takeover premium reaches CFHL's minority holders, who can neither sell nor steer it.
Two, a cheaper direct route. CIFC is listed. One rupee of CIFC stake costs Rs 0.41 through CFHL. An investor who wants CIFC can buy it directly, so the gap is the price of an extra layer with no vote in CIFC.
Three, cash stays inside CIFC. CFHL's share of CIFC's profit is Rs 2,289 crore, but it receives Rs 74.6 crore in dividends, about 3%. The payout is set by the promoter group.
Four, the payout is not CFHL's call. CIFC has paid a flat Rs 2 a share since FY2013 while profit roughly doubled between FY23 and FY26.
What would close the gap: a merger or swap that collapses the holding layer, or a higher CIFC payout. Neither is announced, and we do not forecast either. Our 50% base discount simply assumes some narrowing.""",
# 6
f"""[About 1.5 minutes] On earnings, we look through to what CFHL shareholders effectively own. The bridge is CFHL's share of CIFC's profit, plus 60% of Chola MS, plus the parent's own contribution after removing the dividends it receives, which would otherwise be double counted. FY26 ties to the reported attributable profit of Rs 2,441 crore.
Attributable profit rises from Rs {n(pat[0])} crore in FY26 to Rs {n(pat[1])} crore in FY27E, Rs {n(pat[2])} crore in FY28E and Rs {n(pat[4])} crore in FY30E. EPS goes from Rs {n(eps[0])} to Rs {n(eps[2])} in FY28E.
CIFC supplies nearly all of it. Two things to notice. The FY27E dip in the insurance contribution: profit falls to Rs 52 crore after a weak first half, and we rebuild it to Rs 588 crore by FY30E as the combined ratio improves to 110.5%. And from FY28E the parent line is negative, because of the interest on the QIP take-up, which I will explain in the risks.""",
# 7
f"""[About 1.5 minutes] This is the engine. CIFC's standalone profit goes from Rs {n(cifc[0])} crore in FY26 to Rs {n(cifc[4])} crore in FY30E, a {cc*100:.0f}% CAGR. These forecasts come from our in-house CIFC model, re-based in late November on the first-half results and the second-quarter call. Management guided to AUM growth of 22 to 23% and credit cost near 1.5% for FY27.
CFHL's stake is held at 43.75% throughout, which means we assume it keeps pace with the QIP. The valuation multiple is 3.8 times P/ABV on March 2028 adjusted book value of Rs 525 a share. The market is currently paying about 3.3 times on the same basis, so we assume a modest re-rating consistent with CIFC's growth and return profile.""",
# 8
f"""[About 1.5 minutes] The insurance business is the swing factor: small in value, large in sentiment. FY26 profit was Rs 253 crore on gross premium of Rs 9,110 crore. The first half of FY27 reset that: profit of Rs 8 crore, with a profit of Rs 128 crore in the first quarter and a loss of Rs 120 crore in the second, from natural-catastrophe claims and motor own-damage losses.
We assume a second-half pre-tax profit of Rs 60 crore, which is a judgement, and a combined ratio of 115% in FY28E easing to 110.5% by FY30E. That takes profit to Rs 588 crore in FY30E.
In value terms, at 1.8 times book on FY27E net worth, CFHL's 60% is Rs 3,321 crore, or Rs 177 a share. The market ascribes nothing to it today. So this is a free option on a recovery rather than a pillar of the case: it is only 4% of SOTP value.""",
# 9
f"""[About 2 minutes] The sum of the parts. Read down the base column. CIFC stake at 3.8 times P/ABV is Rs {n(SO['C9'].value)} crore. Chola MS at 1.8 times book is Rs {n(SO['C15'].value)} crore. The third line, other holdings and parent cash, is negative Rs {n(abs(SO['C21'].value))} crore because we deduct the roughly Rs {n(out)} crore CFHL would borrow to take its pro-rata share of CIFC's QIP.
SOTP value is Rs {n(SO['C24'].value)} crore, or Rs {n(sotp)} per share. Applying a 50% holding discount gives Rs {n(fv)}. The bear case uses 3.0 times on CIFC, 1.0 times on the insurer and a 60% discount, giving Rs {n(bear)}, {abs(bear/cmp_-1)*100:.0f}% below today's price. The bull case uses 4.5 times, 2.8 times and a 40% discount, giving Rs {n(bull)}.
On the right: the market discount is 61% against our 50%, an 11-point cushion. Note that fair value is a twelve-month view on FY28E book value.""",
# 10
f"""[About 1.5 minutes] This grid shows how fair value moves with the two assumptions that matter: the holding discount down the side and the CIFC multiple across the top. The navy cell is our base case, Rs {n(fv)}.
Almost the whole grid is above today's price of Rs {n(cmp_,0)}. The only red cell is a 60% discount combined with CIFC at 3.0 times, where fair value is Rs 1,326.
Rules of thumb: each five points of discount is about Rs 209 a share, and each 0.4 turns of CIFC P/ABV is about Rs 216. So you can make your own call. If you think the discount stays at 60% and CIFC holds 3.8 times, fair value is about Rs 1,672, still above the current price.""",
# 11
f"""[About 1 minute] This chart separates two sources of return. The navy bars are SOTP value per share if our base multiples hold, growing at 24% a year from Rs {n(SO['B64'].value)} in FY26 to Rs {n(SO['F64'].value)} in FY30E. The teal bars apply the 50% discount.
The point on the right: at Rs 1,401, you are paying only about 9% above the FY26 fair value of Rs {n(SO['B65'].value)} for a business whose SOTP value is expected to be 2.4 times larger by FY30E. Even if the discount never narrows, value compounds. Narrowing is the extra.""",
# 12
f"""[About 1 minute] Peers. CFHL's discount of 61% is wider than the discount reported for Bajaj Holdings, which public commentary puts at about 25 to 35% recently, after about 50% in FY24 and FY25. I want to be transparent that the peer figures are indicative: they come from public commentary, not our own computation, and Tata Investment's discount is not computed. Jio Financial and Bajaj Finserv are operating holding companies and not pure comparables.
So narrowing is plausible but not assumed. Our 50% sits within the range seen at Bajaj Holdings. Catalysts: a higher payout from CIFC and Chola MS, a recovery in insurance profit, or any simplification of the group structure, none of which is announced.""",
# 13
f"""[About 2 minutes] Risks. Four.
One, the discount persists or widens. Cash return is Rs 74.6 crore a year. At a 60% discount the base case falls to Rs 1,672. The bear case is Rs {n(bear)}.
Two, CIFC de-rates. SOTP value is 96% CIFC, so each 0.4 turns of P/ABV moves fair value by about Rs 216. We would track asset quality and return on assets.
Three, the insurance recovery slips. Our FY27E profit of Rs 52 crore rests on a second-half pre-tax profit of Rs 60 crore. It is only 4% of SOTP value.
Four, the QIP. CIFC's Rs 5,000 crore QIP was approved by shareholders in December and, per press reports, allotted that month. Holding CFHL's stake constant means taking about Rs {n(out)} crore pro-rata, which we assume is borrowed at 8.5%. That costs about Rs {n(intr)} crore a year and turns parent profit negative from FY28E. We deduct the borrowing from SOTP value. Important caveat: we do not know that CFHL is participating, and the exchange filing on the allotment was not available to us. If it does not participate, the stake dilutes to about 42% and the debt goes away; the net effect on fair value is small.""",
# 14
f"""[About 1 minute] To close. One, quality at a discount: CFHL gives look-through exposure to CIFC's earnings, growing at 23 to 26% a year, at 41% of the stake's value. Two, skewed outcomes: base Rs {n(fv)}, {up*100:+.0f}%; bull Rs {n(bull)}; bear Rs {n(bear)}, {(bear/cmp_-1)*100:.0f}%. Three, patience: returns come from SOTP value growth and discount narrowing, not dividends, so this suits a 12 to 24 month horizon.
Next steps on our side: refresh prices to a single date, recompute the peer discounts from filings, and track the insurer's third-quarter combined ratio against our second-half assumption. Happy to take questions.""",
# 15
"""[Reference only; do not present.] Basis of preparation: sources are CFHL's FY26 annual report, Q1 and Q2 FY27 results, and our in-house holdco model dated 24 December 2026 as updated 30 December. CFHL and CIFC prices are from different days (17 and 22 December). Judgement inputs: Chola MS forecasts, 3.8 times CIFC P/ABV, 1.8 times Chola MS P/B, the 50% discount and the 8.5% funding cost. The deck is unrated and is not a recommendation to buy or sell.""",
    ]

QA = [
("Why would the discount narrow at all?", "Our 50% is an assumption, not a forecast. Triggers are a higher CIFC payout, an insurance recovery, or a simplification of the group structure. None is announced. Even with no narrowing, SOTP value compounds at about 24% a year."),
("Why not just buy CIFC directly?", "You can, and it is the cleaner way to own the franchise. CFHL is the cheaper way: Re 1 of CIFC stake costs Rs 0.41, so the trade-off is a controlling-group layer with a low payout against a 59% lower entry price on the same asset."),
("Is the 3.8 times P/ABV justified?", "It is on March 2028 adjusted book value of Rs 525 a share. The market pays about 3.3 times today on that basis, and CIFC's growth and returns support some re-rating. Each 0.4 turns is about Rs 216 a share of CFHL fair value."),
("What if CFHL does not take part in the QIP?", "The stake would dilute from 43.75% to about 42%, there would be no Rs 2,190 crore borrowing and no interest cost. Look-through profit would be slightly lower and fair value close to our earlier Rs 2,072. The net effect is small either way."),
("How reliable are the peer discounts?", "Indicative only. Bajaj Holdings figures are from public commentary, not our computation. Tata Investment is not computed. We plan to recompute them from filings."),
("What is the dividend outlook?", "CFHL receives Rs 74.6 crore a year from a flat Rs 2 CIFC dividend. Every extra Re 1 per CIFC share is Rs 37 crore to CFHL. A higher payout is the quickest catalyst, but it is the promoter group's decision."),
("Why is the insurance business worth anything at 1.8 times book?", "It is a judgement near the low end for listed general insurers given FY26 ROE of about 8% and a weak FY27E. It is only 4% of SOTP value, so even zero would cut fair value by roughly Rs 90 a share."),
]
