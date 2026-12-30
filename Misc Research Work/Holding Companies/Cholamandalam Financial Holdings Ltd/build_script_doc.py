import os, sys, re
from pptx import Presentation
from docx import Document
from docx.shared import Pt, RGBColor
D = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, D)
import deck_notes
prs = Presentation(os.path.join(D, "Cholamandalam Financial Holdings - Institutional Deck.pptx"))
doc = Document()
st = doc.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(11)
doc.add_heading("Cholamandalam Financial Holdings: speaker script", 0)
doc.add_paragraph("Institutional investment idea, 15 slides, about 16 to 18 minutes plus questions. Figures match the deck dated 30-Dec-2026. Unrated.")
total = 0
for i, sl in enumerate(prs.slides, 1):
    title = next((sh.text_frame.text for sh in sl.shapes if sh.name == "Title"), "Title slide")
    h = doc.add_heading(f"Slide {i}: {title}", 2)
    note = sl.notes_slide.notes_text_frame.text
    total += len(note.split())
    for para in note.split("\n"):
        if para.strip(): doc.add_paragraph(para.strip())
doc.add_heading("Likely questions and suggested answers", 1)
for q, a in deck_notes.QA:
    p = doc.add_paragraph(); r = p.add_run(q); r.bold = True
    doc.add_paragraph(a)
out = os.path.join(D, "Cholamandalam Financial Holdings - Speaker Script.docx")
doc.save(out); print(out, "words:", total)
