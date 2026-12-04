---
name: utkarsh-sfb-model-notes
description: "Utkarsh SFB Q2FY27 model update (2-Dec-2026) - Qtrly col AA, loss-making turnaround, driver cells, deposit/accrued-interest convention, bugs fixed, PAT -1,238/+2,140 Mn, CRAR <15% FY28E, stale CMP"
metadata:
  node_type: memory
  type: project
  originSessionId: 703cac3b-0044-40fe-b166-cf9af1f7f904
  modified: 2026-12-02T17:12:25.083Z
---

Utkarsh Small Finance Bank - Q2FY27 update, 2-Dec-2026 (queue No.8, last bank; queue now empty). Same old-style bank template as Jana/Ujjivan ([[jana-sfb-model-notes]], [[ujjivan-sfb-model-notes]], queue in [[banks-model-q2fy27-queue]]).

**Files:** `Banks Model\Small Finance Bank Model\Utkarsh Small Finance Bank - Model.xlsm` identical copy in `Result Update\Q2FY27 Result Update\Small Finance Banks\Utkarsh Small Finance Bank\` (backup in `_backup`). RU `Utkarsh Small Finance Bank_Q2FY27RU_write up.docx` (fill 0.81) and `Utkarsh Small Finance Bank Q2FY27 Concall Key Takeaways.docx` there. Scripts in scratchpad: utk_lib/A/C/E, build_utk, stat_utk (not durable).

**Layout:** annual columns J=FY25, K=FY26A, L=FY27E, M=FY28E only (no FY29/30; Borrowings/Sub Debt use O/P/Q). Qtrly: Y=Q4FY26, Z=Q1FY27, AA=Q2FY27 (V/W = Q1/Q2FY26). Rs Mn (statutory lakh / 10).

**Convention:** model deposits EXCLUDE accrued interest (~4.56% of reported, Rs 10,900 Mn at Sep-26) which sits in other liabilities - so Qtrly deposits 227,793.5 vs reported 238,693.5; model CASA ratio (22.5%) reads above reported 21.4%. Other-income lines = deck Cr x10, "Other" is the balancing formula. NPA movement rounded to Rs 10 Mn (Q1 closing 11,650 vs deck 11,630).

**Driver cells (FY27E / FY28E):** BS!L102/M102 adv growth 14%/22%; BS!L103/M103 CD 0.85/0.88; Yields!L7/M7 advances yield (goal-seek, ~16.4%); Resource Costs!L17/M17 TD rate (goal-seek); PL!L33/M33 CEB; PL!L49/L52 staff per employee / other per branch (M = +7%/+8%); Operational!L5/M5 = 0 (no new branches); Asset Quality L8/L10/L14/L16 slippage / reductions / recoveries / write-off %, L34 (goal-seek to provisions 5,200 / 3,700); BS!L41/M41 borrowings = balancing item for other liabilities 17,000 / 19,500. Goal Seek needs constant changing cells.

**Bugs fixed:** Capital Analysis!L11/M11 pointed to PL!M106/N106 (next year / blank) - now PL!L106/M106 on Sep-26 Tier I 19,070 base; Ratios K:M rows 110-112 (CAR/T1/T2) were one column back; ESOP BS!L11 dropped in forecast; branches +80/yr removed; stale 18.5% yield / 9% TD rate / 6.0 slippage drivers; dividend Rs 0.1 FY28E set to nil. Asset Quality write-offs set high (48% of opening FY27E) because otherwise roll-forward grosses NPA provisions to ~78% PCR vs actual 55.5%.

**Results:** Q2FY27 PAT -698.5 Mn (Q2FY26 -3,485), PPoP 852, provisions 1,659, NII 4,353, GNPA 5.96% / NNPA 2.74%, CRAR 17.05% (T1 12.78%). FY27E PAT -1,238 Mn (H2 about -200), FY28E +2,140 Mn (RoAE 7.8% vs mgmt 15% aspiration); NII 17,800 / 21,100; provisions 5,200 / 3,700. Forecast CRAR 16.3% / 14.7% - FY28E below the 15% minimum, equity raise (mgmt flagged FY28) NOT modelled. Tier II 8,360 Mn (incl planned Rs 200 Cr). ABV 11.65 / 12.95.

**Caveats / open:** CMP on Ratios!G5 = 11.16 is only the cached price in the valuation file (live Stocks cell shows #VALUE!) - refresh. TP = 0.85x FY28E ABV = Rs 11.0, my own pick, UNCONFIRMED. Valuation file Utkarsh row (Banks tab row 35) still shows old FY27E/28E (-1,482 / -916) and TP blank - needs refresh. Mgmt guidance: 25-30% growth FY27 (needs ~17% H2 - model 14%), double-digit ROE exit Q4FY27, FY28 ROE 15%, C/I ~75% FY27 / 60-65% FY28; call transcript NIM "8.8%" looks like a mishear (deck says ~8%). Q1 provisions had one-offs (Rs 75 Cr CGFMU credit + Rs 65 Cr ARC) so Q2 provisions look higher QoQ though credit cost improved on adjusted basis. NOT committed as of 2-Dec-2026.
