---
name: sotp-double-counting-methodology
description: "General SOTP-building lesson — a holding company's own \"standalone/parent\" bucket must be net of every investee's carrying value valued elsewhere, or the total is inflated"
metadata:
  node_type: memory
  type: feedback
  originSessionId: fb0bd404-dc19-4d7e-b64b-567f06110236
  modified: 2026-09-28T08:39:19.727Z
---

When building a Sum-of-the-Parts (SOTP) valuation for a holding company, the "Standalone" or "Parent-only" bucket must exclude the carrying value of **every** investment in a subsidiary/JV/associate that is **also** separately valued in its own SOTP section. Using the parent's raw standalone net worth (or audited Ind AS 112 "Parent" net-assets figure) as-is will double-count value, because a holdco's own balance sheet is structurally dominated by "Investment in Subsidiaries" — that carrying value sits inside standalone net worth by definition.

**Why:** Found on the [[jio-financial-services-jcl-model-notes]] JFSL SOTP model. The user first noticed "Jio Standalone is almost same [between years] but value per share has huge difference," which led to discovering the Standalone bucket was hardcoded far too high (larger than the entire consolidated group's equity). The first fix (netting out only the single largest investee, RIIHL) was still wrong — it left Jio Credit and six other subsidiaries' carrying values inside the "Standalone" residual, each of which was ALSO separately valued in its own section. Only netting out ALL investee carrying values brought the Standalone bucket down — BUT the first "complete" version (Rs 742 Cr) was itself wrong: it double-netted the subsidiaries by subtracting a subtotal that already covered them (Rs 20,680.44 Cr = cost of ALL subsidiaries, mislabelled as RIIHL-only) AND their net assets again, and it never netted the JVs' cost. The correct residual is ~Rs 7,954 Cr, because a holdco that hoards cash (JFSL parent holds Rs 6,743 Cr of its own treasury funds) has real standalone value. **Lesson: the right deduction is the parent's disclosed cost of investments (standalone investments note), read from the note's line items — never assume a summary-page figure is one entity's cost, and never mix "cost" and "net assets" as deductions for the same investee. Do not assume "a pure holdco residual should be near-zero" — check what liquid assets the parent itself holds.**

**How to apply:** Any time a SOTP is built for a holding company (not just JFSL) with a "Standalone/Parent" line item at the top:
1. Identify every subsidiary/JV/associate valued separately elsewhere in the SOTP.
2. Net ALL of their carrying values (or, if undisclosed, their own audited net assets as a proxy) out of the parent's raw standalone net worth.
3. Flag transparently that using current net assets as a carrying-value proxy is a *conservative* approximation for loss-making investees (their true invested cost likely exceeds current net assets, since losses have eroded it) — so if anything the residual "shell" value is slightly overstated, not understated.
4. Don't presume the residual will be small. Reconcile instead: (Ind AS 112 gross net assets of all entities) − (eliminations) must equal consolidated equity; the SOTP's book-basis sections summed together with the Standalone residual should land on that same number. If the sections sum well below consolidated equity, the Standalone bucket has been over-netted.
