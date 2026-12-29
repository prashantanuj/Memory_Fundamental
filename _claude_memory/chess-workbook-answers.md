---
name: chess-workbook-answers
description: Chess workbook scan-to-printable conversion (E:\Aahan\Chess) - method, file layout, print format, saved scripts
metadata:
  type: feedback
---

Folder `E:\Aahan\Chess\Wisdom Chess Workbook\` (as of 22-Dec-2026):
- `Scan\Chess workbook V3 P<n>.jpeg` - photos, named by the printed page number
- `Chess workbook V3 Answers.docx` - all answers, one page per workbook page
- `Chess workbook V3 print.pdf` - home-printing version, the preferred format
- `Chess workbook V3.pdf` - earlier four-boards-per-page portrait version

**Scan to printable form, steps:**
1. Rename new photos in page order (`... P<n>`). Ask before removing retakes.
2. Read each photo and write every position as text, e.g. `"Kc2 Rg6 Rf5 / Ka7"` (white / black). Zoom on unclear squares.
3. Check each with `chess-tools/mate2_solver.py` (mate-in-2; for Black to play, mirror ranks and swap colours). No solution or several odd ones means a piece was misread. python-chess is not installed.
4. Add the positions to the `PAGES` dict in `chess-tools/practice_sheets.py` and run it (run from a scratch folder, it writes preview PNGs to the current folder and overwrites the print PDF).
5. Look at every page preview before handing over.

**Print format:** A4 landscape, 300 dpi, two boards per page; each workbook page splits into `<n>A` and `<n>B` using the workbook page number (user correction: not 1A, 1B). Green (118,150,86) and cream (238,238,210) board (user chose green as tournament colour), coordinates, "White/Black to Play", move boxes, name and date line, "Workbook page <n>" bottom left, no answers. The script is set up for the "Checkmate in Two Moves" section (title and Black-to-play from puzzle 27 are hardcoded).

**Why:** the user wants one file of each kind and removed the repetitive per-page files.
**How to apply:** add new pages to the existing Word file and print PDF; do not recreate per-page files or a Print folder. Re-list the folder first, the user rearranges it.
