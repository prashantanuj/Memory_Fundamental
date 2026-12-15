# Memory_Fundamental

Working archive of BFSI equity-research work: financial models, result reviews, notes and the scripts that build them.
Source documents (PDF / PPT / old `.doc`) are deliberately **not** tracked (see `.gitignore`); they live only on the local drive.

## Start here
Open `AI Work Index.xlsx`: one row per company with links to this quarter's model, results, transcript, call summary, write-ups and annual report, and a flag where the working copy of a model differs from the main one. The `Quick links` tab has the files used every week. To refresh it, run `_Tools/Refresh Index.bat` (close the index first).

## Folders

| Folder | What it holds |
|---|---|
| `Banks Investor Presentation & Results/<quarter>/<company>/` | Source filings: result, PPT, press release. Untracked - PDFs only. |
| `Con Call Transcript/<quarter> .../` | Transcripts and call summaries, flat, one folder per quarter. |
| `Banks Model/` | Main bank models: `PSB Model`, `Private Banks Model`, `Small Finance Bank Model`. |
| `NBFCs Model/<company>/` | Main NBFC models (`Financial Model/`), plus `_quarterly_build/`. |
| `Result Update/<quarter> Result Update/` | All result work for a quarter: `Banks/`, `NBFCs/`, `Small Finance Banks/` (one folder per company for write-ups, concall notes and working model copies), status files and result calendar. |
| `Result Review/` | Cross-bank tracking workbooks. |
| `Result Preview/` | Older quarterly previews. |
| `Valuation Update/` | The valuation estimates workbook. |
| `Banking Industry Data/` | RBI data: master workbooks, source files, monthly reports (see its README). |
| `Morning Meeting Notes/` | Current month's briefings at the top; earlier months in `YYYY-MM/`. |
| `One Pager Note/` | This year's notes at the top; older ones in `Earlier Years/<year>/`. |
| `Annual Report Banks & NBFCs/`, `Annual Report Financial Services/` | Annual reports by fiscal year (financial services = insurers, brokers, wealth managers, CARE Ratings). |
| `Financial Services Investor Presentation & Results/<quarter>/<company>/` | Source filings (PPT, result) for insurers and non-lending financials, same layout as the Banks folder. |
| `Financial Services Model/<company>/Financial Model/` | Models and working files for insurers and non-lending financials (plus `Insurance earlier work`). |
| `IPO Notes/` | IPO work. |
| `Misc Research Work/` | Ad-hoc studies: `Sector Studies/`, `Company Work/`, `Notes/`, `Reference/` (incl. untracked `ECL Modeling Project/`). |
| `Performance Appraisal/`, `Voice Recordings/` | Appraisal files; recordings and transcripts. |
| `_Tools/` | Index builder, move log, scratch dumps. |
| `_claude_memory/` | Claude Code memory notes. Start with `MEMORY.md`. |

`Suggested Cleanup - for approval.xlsx` lists files that could be deleted; nothing is deleted without approval.

## Conventions
- Rs Cr unless a model says otherwise; fiscal year ends March (FY26 = Apr-25 to Mar-26).
- Models: blue = hard-coded input, black = formula; key lines bold/shaded.
- Rebuild a Quarterly tab: `python -I "NBFCs Model/_quarterly_build/co_<company>.py"` (needs Excel + pywin32 on Windows).
