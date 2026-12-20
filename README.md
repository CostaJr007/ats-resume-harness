# ats-resume-harness

Scripts and workspace rules for generating single-column `.docx` and `.pdf` resumes and cover letters from JSON, with automated ATS extraction checks.

## How it works

1. You keep your real work history, project inventory, and constraints in `Master_Profile.md`, `Projects_Catalog.md`, and `GEMINI.md` so an AI coding agent only pulls verified facts.
2. You build a structured JSON file (see `examples/sample_resume.json`) for a specific job description.
3. `scripts/generate_resume.py` (or `scripts/generate_cover_letter.py`) writes a clean single-column `.docx` using `python-docx` and converts it to `.pdf` with LibreOffice headless (`soffice.exe`).
4. `scripts/validate_ats.py` inspects the `.docx` XML and the rendered `.pdf` before you send it.

## Checks in `validate_ats.py`

- **DOCX XML:** confirms zero tables, text boxes, embedded images, headers/footers, orphaned hyperlink relationships, or blocked private repository URLs (`--private-slugs`).
- **PDF text parity:** extracts text using three separate libraries (`PyMuPDF`, `pdfplumber`, and `pypdf`) and fails if any parser drops characters compared to the `.docx`.
- **Fonts & layout:** verifies embedded font streams, printable margins, contact details on page 1, and that no job or project block splits across a page break.
- **Reverse chronological order:** verifies `experience` entries in `--input-json` are ordered most-recent-first by end date.

## Usage

Requires Python 3.10+ and LibreOffice installed for PDF conversion.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt

python scripts/generate_resume.py `
  --input examples/sample_resume.json `
  --output-docx examples/Sample_Resume.docx `
  --compact-level 1

python scripts/validate_ats.py `
  --docx examples/Sample_Resume.docx `
  --pdf examples/Sample_Resume.pdf `
  --input-json examples/sample_resume.json `
  --expected-pages 1
```

## Repo layout

- `.agents/skills/tailor-resume/SKILL.md` — reusable step-by-step agent skill for grounded, plain-language resume tailoring.
- `scripts/generate_resume.py` — builds `.docx` and `.pdf` resumes (`--compact-level` `0`, `1`, or `2`).
- `scripts/generate_cover_letter.py` — builds 1-page `.docx` and `.pdf` cover letters with matching header formatting.
- `scripts/validate_ats.py` — runs the DOCX XML, chronological order, and three-parser PDF checks.
- `examples/sample_resume.json` — minimal example payload using fictional data.
- `GEMINI.md` — sample workspace rules to prevent fabricated tools, misordered dates, or private repo links.
