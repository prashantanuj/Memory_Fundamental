# Memory_Fundamental

Working archive of BFSI equity-research work: financial models, result reviews, notes and the scripts that build them.
Source documents (PDF / PPT / old `.doc`) are deliberately **not** tracked (see `.gitignore`); they live only on the local drive.

## Folders

| Folder | What it holds |
|---|---|
| `NBFCs/` | One sub-folder per NBFC (~23 companies: housing finance, vehicle/gold/MFI lenders, diversified). Each has a `Financial Model/` with the 9-tab openpyxl model (IS, BS, ratios, forecast, Quarterly) plus extract `.md` and the `build_*.py` script. Also `_quarterly_build/` (the spec-driven builder that rebuilt every model's Quarterly tab, Q1FY26-Q1FY27) and `_memory_notes/` (older copy of the memory notes). |
| `Non Lending NBFCs/` | Broking / wealth / ratings names (360 ONE, Angel One, CARE Ratings, Nuvama) - 6-tab template models, data dumps and scripts. |
| `Banks Model/` | Bank models split into `PSB Model`, `Private Banks Model`, `Small Finance Bank Model` (xlsx / xlsm / xls). |
| `Banking Industry Data/` | RBI industry workbooks: lending and deposit rates, MCLR, sectoral deployment of bank credit, fortnightly SCB data. |
| `Banks Investor Presentation & Results/` | Quarter-by-quarter bank source filings (Q1FY21 onwards). Untracked - PDFs only. |
| `Life Insurance/` | Life / health insurer models (HDFC Life, ICICI Pru, SBI Life, Niva Bupa, earlier work) with IRDAI disclosure extracts, JSON and build scripts. |
| `Result Review/` | Cross-bank quarterly tracking workbooks (`Bank Wise Quartely Performance.xlsx`, review sheets). |
| `Result Update/` | Per-quarter result-update files (Q1FY27, Q2FY27): updated model workbooks and result notes. |
| `One Pager Note/` | Management-call / result one-pagers and thematic notes (Word), named `<Company> <date>.docx`. |
| `Morning Meeting Notes/` | Daily "BFSI Morning Briefing" Word notes (from Sep-2026). |
| `Misc Research Work/` | Ad-hoc studies: IRDAI commission-cap notes, bulk-deposit / FD rate comparisons, PSB vs private comparison, conference transcripts, Moneyview. |
| `IPO Notes/` | IPO write-ups (e.g. Moneyview). |
| `Client Proposals/` | Client-facing proposal workbooks (e.g. pledge-limit proposal). |
| `Personal Work/` | Personal documents. Local only: not tracked. |
| `_claude_memory/` | Claude Code memory notes: per-company model gotchas, workflows and house conventions that let a new session continue the work. Start with `MEMORY.md` (index). |

Root files: `care_model_dump.txt`, `sunidhi_dump.txt`, `sunidhi_styles.json`, `log2024.txt` are scratch dumps used while building templates.

## Conventions
- Rs Cr unless a model says otherwise; fiscal year ends March (FY26 = Apr-25 to Mar-26).
- Models: blue = hard-coded input, black = formula; key lines bold/shaded.
- Rebuild a Quarterly tab: `python -I NBFCs/_quarterly_build/co_<company>.py` (needs Excel + pywin32 on Windows).
