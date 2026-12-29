---
name: bfs-holdco-model
description: "Bajaj Finserv (BFS) holdco model + report built 29-Dec-2026 in Misc Research Work\\Holding Companies, same workflow as CFHL; stakes, SOTP results, data gaps"
metadata:
  node_type: memory
  type: project
  originSessionId: 87f77796-7d0e-4247-a226-1aff28453373
  modified: 2026-12-29T09:40:34.225Z
---

Folder: `D:\AI Work\Misc Research Work\Holding Companies\Bajaj Finserv Ltd\` - `Bajaj Finserv - Holdco Model.xlsx` (11 tabs: Summary, Inputs, Parent, Bajaj Finance, Bajaj General, Bajaj Life, Q2FY27 Actuals, Look-through, SOTP, Holdco Peers, Sources; `build_bfs_model.py`, recalc/verify via Excel COM `recalc_dump.py` - run it after every rebuild so cached values exist), report `...Holdco Report.docx/.pdf` (`build_report.py`, 4 pages, UNRATED). Built by cloning the [[cfhl-holdco-model]] workflow.

Facts: BFS = unregistered CIC; holds 319.37 Cr Bajaj Finance shares (51.32% Mar-26, 51.30% Sep-26, cost 3,099.58), 77.33% each of Bajaj General and Bajaj Life (renamed from Bajaj Allianz; Allianz fully exited Mar-26; BFS paid 939 Cr for 1.01% => ~92,970 Cr both), emerging businesses at cost ~3,029. Bajaj Life EV 25,299 Mar-26 (AR26 MD&A p55), VNB 1,626, NBM 19.2%. Standalone: dividend FY26 1,788 (all BFL), H1FY27 3,404 (Bajaj General 1,488 + BFL 1,916); attributable PAT FY26 9,801, H1FY27 5,890; shares 160.02 Cr.
Results (CMPs BFS 1,865 on 11-Dec, BFL 1,097.85 on 26-Nov): NAV/share base 2,826, market discount 32.0%, BFS mkt cap = 85.1% of BFL stake alone; FV base 2,120 (+14%), bear 1,458, bull 2,815; FY27E/28E attributable PAT 12,973 / 16,743 (EPS 81/105).

**Why/gotchas:** BFL forecasts are copied from the Bajaj Finance house model (standalone PAT/ABV/DPS; consolidated factor 1.126 judgement; QIP 11,700 + warrants 5,800 at 1,010 modelled FY27E-28E - verify against filing). Insurer FY27E-30E, Life EV roll (14.5%), VNB 13x, General 4.3x P/B, emerging drag -800/yr and 25% discount are judgement (yellow). Parent liquid goes slightly negative in FY28E after warrants (funded at 8%). Look-through BV ties to reported only via a balancing item (~12k Cr, BHFL above standalone). BSE API trick works (strCat=Result) but 'Annual Report' category returned Bad Request - AR PDFs came from bajajfinserv.in/finserv-digital-annual-report-fy26/assets/pdf/. Source PDFs saved in `Source Data`. openpyxl: any text starting with "=" becomes a formula and makes Excel refuse to open the file.
