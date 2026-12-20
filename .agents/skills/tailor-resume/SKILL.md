---
name: tailor-resume
description: >-
  End-to-end ATS-safe resume tailoring pipeline. Use when the user provides a
  job description, target role, or asks to generate, tailor, or audit a resume
  or cover letter using this harness.
---

# Tailor Resume Skill (ATS-Safe Harness Pipeline)

This skill standardizes how tailored resumes and cover letters are planned, grounded in verified facts, edited in plain language, generated as fresh `.docx` + `.pdf` files, and validated for ATS parsing.

## Pipeline Steps

### 1. Analyze the Job Description
- Extract the target role title, seniority, core technical stack, domain keywords, and target page count (`1` page for Co-op/Entry/strict 1-page requests, or `2` balanced pages when experience and 4–5 projects warrant it).

### 2. Ground Content in Verified Facts (Zero Fabrication)
- Pull roles, dates, metrics, education, certifications, and project bullets strictly from `Master_Profile.md` and `Projects_Catalog.md`.
- Select the 3–5 projects most aligned with the role.
- Never invent technologies, metrics, certifications, or responsibilities to match a job description.
- **Reverse chronological order (mandatory):** Order `experience`, `projects`, and `education` most-recent-first (`Present` / current first, then descending by end date).
- **Privacy rule:** Never expose `github.com/...` URLs for private repositories. Use public product URLs or omit the link.
- Keep a clean single-column section order:
  `PROFESSIONAL SUMMARY` → `PROFESSIONAL EXPERIENCE` → `PROJECTS` → `TECHNICAL SKILLS` → `EDUCATION & CERTIFICATIONS`.

### 3. Plain-Language Editorial Review (Required)
- Read every summary line and bullet as a hiring manager would.
- Write concrete actions: what was built or changed, what problem it solved, and a verified result or scope when available.
- Remove filler and self-praise (e.g., "results-driven", "passionate", "cutting-edge", "world-class", "proven track record", "seamlessly"). Replace vague words like "robust", "scalable", "innovative", or "production-ready" with the actual mechanism or measured scope.
- Keep accurate technical keywords supported by the work (e.g., Python, SQL, PyTorch, RAG, MCP).
- Prefer one main action per bullet (~15–30 words).

### 3B. Optional Tailored Cover Letter
- Keep cover letters to 1 page using `scripts/generate_cover_letter.py`.
- Apply the exact same honesty and plain-language review as Step 3. Avoid generic AI openers/transitions (e.g., `"This role matches how I already build: ..."`, `"Here is how my background aligns..."`), buzzwords, and self-praise — write directly like a developer sending a short, honest note.

### 4. Build Structured JSON Payload
Create a JSON payload matching `examples/sample_resume.json` with `name`, `contact_parts`, `section_order`, `summary`, `experience`, `projects`, `skills`, and `education`.

### 5. Generate Fresh `.docx` and `.pdf`
```powershell
python scripts/generate_resume.py `
  --input <path-to-json> `
  --output-docx <output>.docx `
  --compact-level 0
```
- `--compact-level`: `0` (0.75in margins, 10.5pt body) | `1` (0.60in margins, 10.0pt body) | `2` (0.50in margins, 9.5pt body, tighter spacing for fitting 1 page cleanly).
- Always generate fresh files (never edit existing `.docx` files in-place, which can leave orphaned hyperlink XML relationships).
- If LibreOffice PDF conversion fails because the target PDF is open in a viewer, close the viewer or write to a new filename (e.g., `..._v2.pdf`) and validate against the updated `.docx`.

### 6. Validate ATS Readiness & Order
```powershell
python scripts/validate_ats.py `
  --docx <output>.docx `
  --pdf <output>.pdf `
  --input-json <path-to-json> `
  --expected-pages 1
```
Pass `--private-slugs slug1,slug2` (or list them in a local ignored config) to block private repository URLs from ever appearing in generated files.

Checks performed:
- **DOCX XML:** 0 tables, 0 images, 0 text boxes/drawings, single column, empty header/footer, 0 orphaned hyperlink relationships, no placeholder strings.
- **PDF extraction:** 100% character parity across `PyMuPDF`, `pdfplumber`, and `pypdf`, embedded fonts, printable margins, contact details on Page 1, no glued skill tokens, and no split job/project blocks.
- **Chronological order:** ensures `experience` entries in `--input-json` are ordered most-recent-first by end date.
