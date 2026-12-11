---
name: feedback-live-cmp-layout
description: In ranking/valuation sheets CMP must be a live stock cell, shown next to the name, stock column hidden, freeze after CMP
metadata:
  type: feedback
---

Wherever a current market price appears in a workbook, link it to an Excel stock cell (`=D6.Price`, as in the valuation file), never a typed number. Column order: name, CMP (₹), Stock (live) hidden, then the rest; freeze panes after the CMP column.

**Why:** the user wants to open a ranking and see updated prices without doing anything (asked 11-Dec-2026).

**How to apply:** new or rebuilt sheets with a CMP column, e.g. the quant workbooks via `Quant Analysis\live_prices.py` ([[bank-quant-model]], [[nbfc-quant-model]]). Copy the stock cells with Excel COM, since openpyxl cannot create them ([[nbfc-screener-preserve-user-columns]]).
