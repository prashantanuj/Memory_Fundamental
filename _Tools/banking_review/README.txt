Q2FY27 Banking Review builder. Run from this folder, in order:
  python rc_metrics.py   (reads Result Review\Review sheet - All Banks.xlsx)
  python rc_charts.py    (charts into rc_img; valuation data from the valuation file + AU / IDFC First hard-coded)
  python rc_doc.py       (writes the .docx - back it up first; hand edits in Word are overwritten)
  python rc_pdf.py       (out.pdf and sheet*.png page previews)
Bank rows are set in rc_data.py. old\ holds the recovered history of earlier versions.
