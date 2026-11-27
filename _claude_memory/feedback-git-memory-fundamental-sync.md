---
name: feedback-git-memory-fundamental-sync
description: "Standing rule - keep D:\\AI Work synced to the private GitHub repo prashantanuj/Memory_Fundamental (commit+push at frequent intervals, incl. work log, working style, preferences); NEVER add Co-Authored-By / co-contributor trailers"
metadata:
  node_type: memory
  type: feedback
  originSessionId: 08b59d35-dc52-4d57-94d6-97b08edca3e2
  modified: 2026-11-27T08:21:27.371Z
---

User wants all work (models, notes, scripts, memory notes) mirrored to private repo https://github.com/prashantanuj/Memory_Fundamental (local clone = `D:\AI Work`, branch main, README.md describes folders). Commit and push directly at frequent intervals (after each meaningful chunk of work) and keep README + `_claude_memory/` (copy of this memory dir) updated, including notes on the user's working style and preferences.

**Why:** user treats the repo as the durable archive of all work and of how they like to work; stated explicitly 2026-10 after the repo was created.

**How to apply:**
- After finishing work: copy memory `*.md` to `D:\AI Work\_claude_memory\`, `git add`, commit as user (`git -c user.name="Prashant" -c user.email="prashant.anuj@gmail.com"`), `git push`. Source PDFs/ppt/doc stay ignored (.gitignore); repo must stay private (verify 404 on unauthenticated API if ever in doubt).
- **Do NOT add `Co-Authored-By` trailers or any co-contributor/attribution lines to any commit in any repo** (overrides the default attribution guidance). Earlier commits a294278, 9c8a068 etc. in the NBFCs-era history and the Memory_Fundamental commits made before this rule (8b9fc2c, de25e56, 86bfac6) contain the trailer; rewriting pushed history needs explicit user OK.
- Nested repo NBFCs/.git was renamed `.git.nested-backup` (ignored); NBFCs/Sammaan Capital Ltd/Samman Q1FY27 has its own .git and is ignored.

- 27-Nov-2026: added `*.m4a` to .gitignore (voice recordings; one exceeds GitHub's 100 MB limit; transcripts stay tracked). Left `ECL-modeling-project-main/` (downloaded-looking project with a 28 MB dataset) untracked until the user says to include it. 
- 27-Nov-2026: at the user's request `Personal Work/Mediclaim Doc/` (medical papers and ID-card images, committed in the first commit) was purged from ALL history with filter-branch in a scratch mirror clone and force-pushed (303f31d -> 0f2896f; every commit hash changed, so hashes quoted in older notes no longer resolve). Local files kept; folder and ID-card patterns are in .gitignore. **Never commit identity or medical documents**; check new files for them before staging. Any other clone of the repo must be re-cloned, not merged.

See [[nbfc-quarterly-deep-rebuild]].
