# Result preview build scripts (first used for Q3FY27E, 4-Dec-2026)

## Order of work each quarter
1. Collect banks' business updates into `Result Preview\<QxFYyy>E\Banks\Business Updates\`.
2. Complete the business update sheet.
3. Build / revise the preview.

## Scripts
| Script | What it does |
|---|---|
| `extract.py` | Reads the quarterly tabs of all models (Excel, read-only) into `q\*.json` beside the script. Skips files already extracted, so delete `q\` before a new run. Create `q\` first. |
| `data.py` | Row/column map per model, plus FY27E from the valuation workbook. Update column positions each quarter. |
| `drivers.py` | Estimate rules, margin assumptions by group, company overrides. |
| `build_xlsx.py` | Preview workbook (overwrites it). |
| `build_ppt.py` | Preview deck (overwrites it). Needs `bu.pptx` beside the script: a copy of `Result Preview\Q4FY26E\Business Updates Q4FY26\Banks Q4FY26 Business Update.pptx`. Run after `build_xlsx.py`. |
| `render.py` | Exports deck slides to PNG for a layout check. |
| `build_bu.py` | Business update template. Do NOT re-run once the sheet has been filled in. |

Paths, quarter labels, dates and sector commentary are hard-coded for Q3FY27: change them for a new quarter.
Run from a working copy outside this folder so extracted data and images are not committed.
