PSU Banks NIM and Treasury - thematic report, build files (10-Dec-2026)
Run order, from this folder:
  python gather.py       reads industry data, review sheet, PSU comparison, NIM/treasury workbook -> gather.json
  python psb_ratios.py   reads the Ratios tab of the nine PSU models -> psb.json
  python report.py       writes the Word report, Charts folder and data workbook
  python render.py       exports the PDF and page numbers; run report.py once more to refresh the Contents page
Report text is inside report.py; edit there (or edit the Word file directly if it will not be rebuilt).
