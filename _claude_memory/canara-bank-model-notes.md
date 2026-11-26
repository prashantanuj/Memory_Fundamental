---
name: canara-bank-model-notes
description: "Canara model per-share basis fixed to Rs 2 FV (26-Nov-2026); open items: dividend tax, stale target cell, RU note no longer ties"
metadata:
  node_type: memory
  type: project
  originSessionId: 7a2ff2a7-43c1-4f16-8739-7c6ff13838c6
  modified: 2026-11-26T16:52:53.503Z
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\Banks\Canara Bank\Canara - 2016.xlsx` (Rs mn; Model!V..Z = FY24..FY28E; has external links and charts, edit via Excel COM).

**26-Nov-2026 fix (user asked):** share count was equity / 10 (pre 1:5 split). Now Model rows 68/69/291 = equity/2, rows 376/377 x2, DPS FY04-FY24 restated /5, Summary J113:W113, Valuation C37:E37, CMP Model!G2 = 132.4, Guidance Map D16/E16 = Model!Y59/Z59 (no more /5). Backup `_backup\Canara - 2016_prePerShareFix_20261126.xlsx`. Second pass same day: the model's real Ratios tab is `new ratios` (columns S..X live; I first wrongly treated it as stale) - row 115 now Model!x76/2, both copies. Its own CMP S5 = 125 (used by the RU) differs from Model!G2 = 132.4; its TP S6 (62.83) is not meaningful.

Effect of real dividends (~9,071 mn shares x Rs 5): FY27E ABV 124.5 (was 129.3 on /5 basis), FY28E 138.4 (was 148.2); FY28E PAT 181.3bn (was 182.4); RoE 12.8/14.0%; CRAR 16.5/16.2%.

**Open:** (1) model still deducts 20.4% dividend tax (abolished 2020) - not changed; (2) target price cell Model!H2 reads an FY14-headed column in Final, now Rs 86.6, not meaningful; (3) RU write-up of 17-Nov still carries the old ABV/PAT/RoE/CRAR; (4) resolved 26-Nov: the fixed model was copied to `Banks Model\PSB Model`; user wants both copies kept identical, so mirror any further edit.

**Banks tab column map (valid for this model):** NII r21, PAT r53, PAT g r56, EPS r59, adv r131, adv g r153, dep r90, dep g r159, CASA r163, ABV r293, NIM r199, RoE r372, RoA r371, leverage r141/r86, credit cost (r45+r46+r48)/avg r131, C/I Summary r64 (AA..AE), GNPA r237, NNPA r238, CAR r309, Tier I r307. See [[nbfc-valuation-screener]].
