---
name: openpyxl-live-file-coedit-gotchas
description: Technical gotchas when editing a live .xlsx via openpyxl while the user has it open/co-editing in Excel at the same time
metadata:
  node_type: memory
  type: feedback
  originSessionId: fb0bd404-dc19-4d7e-b64b-567f06110236
  modified: 2026-09-25T20:15:12.641Z
---

When the user is actively working in a live Excel file (a lock file `~$<name>.xlsx` sits next to it) while I'm also making targeted openpyxl edits to it in the same session, several things break in non-obvious ways:

1. **Excel can hold a write lock that fails my save with `PermissionError: [Errno 13] Permission denied`.** This means the file is genuinely open in Excel right now — not a bug in my script. Tell the user plainly and ask them to close it (or save+close) before retrying; don't work around it by writing to a different path.
2. **The user can and does edit the live file directly in Excel between my turns without announcing it** (e.g. changing an assumption cell's value). Always re-read the current state of any cell I'm about to build on from disk immediately before computing or editing — never assume the state matches what I last wrote or last saw. Diffing a fresh read against my last-known values is the only reliable way to catch this.
3. **openpyxl strips ALL cached formula values workbook-wide on save when loaded with `data_only=False`.** This isn't specific to the cells I edited — every formula cell in the file loses its cached `<v>` value, because openpyxl's Cell object in formula-editing mode never retained one to write back. This is not data corruption (formulas are intact, Excel recalculates fine on next open), but it means a follow-up `data_only=True` read immediately after my own save returns `None` for formula cells. **Use the `formulas` package (`formulas.ExcelModel().loads(path).finish().calculate()`) to actually compute fresh values for verification**, not a `data_only=True` re-read, whenever I need to confirm a fix worked right after saving.
4. **Never rebuild/overwrite via the full build script once the user has hand-edited the live file** — only make surgical, targeted cell edits (specific rows/cells named), preserving everything else exactly (their manual row deletions, assumption tweaks, etc.).

**Environment note (this machine):** bare `python`/`python3` in the Bash tool resolve to a Windows Store stub that errors out ("Python was not found..."). Use the full path `/c/Users/prash/AppData/Local/Programs/Python/Python313/python` for any Python one-liner or script invocation.
