# Workspace Rules — Tailored Resumes & Cover Letters

Whenever the user asks to create, tailor, update, or review a resume or cover letter:

1. **Use the `tailor-resume` skill** at `.agents/skills/tailor-resume/SKILL.md`.
2. **Source of truth & strict honesty:**
   - Base all facts, dates, metrics, roles, and skills strictly on `Master_Profile.md` and `Projects_Catalog.md`.
   - Never invent technologies, metrics, or responsibilities to match a job description.
   - Never expose `github.com/...` URLs for private repositories.
3. **ATS-first deterministic generation & ordering:**
   - Always generate fresh `.docx` and `.pdf` files via `scripts/generate_resume.py` or `scripts/generate_cover_letter.py`.
   - Order `experience`, `projects`, and `education` in reverse chronological order (`Present` first, then descending by end date).
   - Never use tables, text boxes, multi-column layouts, embedded images, or headers/footers for contact info.
   - Always run `scripts/validate_ats.py` (with `--input-json`) on the generated `.docx` and `.pdf` before presenting the result.
4. **Plain language and editorial review (resumes AND cover letters):**
   - Remove promotional filler, vague claims, generic AI openers/transitions (e.g., "matches how I already build:", "here is how my background aligns:"), buzzwords, and unnecessary jargon in both resumes and cover letters while keeping accurate technical keywords.
