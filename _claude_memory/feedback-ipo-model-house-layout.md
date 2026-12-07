---
name: feedback-ipo-model-house-layout
description: IPO and new NBFC models must use the full house PL, BS and Ratios layout, never a compact version
metadata:
  type: feedback
---

For any new NBFC / IPO model, PL, BS and Ratios must follow the full layout of the existing NBFC models (Five-Star Business Finance is a good reference): PL in sections (interest income, finance costs, NII, non-interest income, NTI, opex, PPOP, impairment, PBT, tax, PAT, per share); a detailed balance sheet (equity reserves, borrowings by instrument, every asset and liability line); Ratios with all blocks (P&L, BS, both growth matrices, asset quality, yields, operating indicators, capital, valuation, Du Pont).

**Why:** on 7-Dec-2026 the user rejected the compact Veritas model ("PL is not in our format", "BS is also very short", ratios need to be replicated).

**How to apply:** before writing a build script, dump the PL/BS/Ratios labels of an existing house model and replicate them. See [[nbfc-financial-model-workflow]].

Freeze panes (user, 7-Dec-2026): freeze rows above row 4 and column A (cell B4) on every tab.
Ratios tab: price input in row 2, year headings in row 3 (inside the freeze), section bars below without repeated years.
