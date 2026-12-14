# ATS Resume & Cover Letter Harness

A deterministic, anti-hallucination **Harness Engineering** template for tailoring ATS-safe resumes and cover letters with AI coding agents.

Instead of letting an LLM invent experience or format Word documents directly, this harness separates **context grounding**, **editorial review**, **deterministic rendering**, and **multi-parser verification**:

```text
Job Description
   │
   ▼
[1. Grounding]     Master_Profile.md + Projects_Catalog.md (single source of truth)
   │
   ▼
[2. Guardrails]    GEMINI.md + SKILL.md (zero-hallucination & plain-language rules)
   │
   ▼
[3. Build]         Structured JSON ──► generate_resume.py / generate_cover_letter.py (DOCX + LibreOffice PDF)
   │
   ▼
[4. Verify Gate]   validate_ats.py (DOCX XML + PyMuPDF + pdfplumber + pypdf parity & page-break checks)
```

## Why a Harness?

- **Zero Hallucination:** Every role, date, metric, and tool must trace back to `Master_Profile.md` or a live repository check.
- **No AI Slop:** An explicit editorial pass strips generic filler (*"results-driven"*, *"leveraged synergies"*) and keeps concrete actions.
- **Deterministic Layout:** `python-docx` + LibreOffice headless conversion produces clean single-column `.docx` and `.pdf` files with zero tables, text boxes, or orphaned hyperlinks.
- **Multi-Parser ATS Gate:** `validate_ats.py` verifies 100% character parity across three independent PDF extractors (`PyMuPDF`, `pdfplumber`, `pypdf`), embedded fonts, printable margins, and zero split job/project blocks across page breaks.

## Quick Start

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt

# 1. Generate DOCX + PDF from structured JSON
python scripts/generate_resume.py `
  --input examples/sample_resume.json `
  --output-docx examples/Sample_Resume.docx `
  --compact-level 1

# 2. Run multi-parser ATS validation
python scripts/validate_ats.py `
  --docx examples/Sample_Resume.docx `
  --pdf examples/Sample_Resume.pdf `
  --input-json examples/sample_resume.json `
  --expected-pages 1
```

## Customizing for Yourself

1. Create your own `Master_Profile.md` and `Projects_Catalog.md` (see `examples/`).
2. Keep your personal guardrails in `GEMINI.md` and `.agents/skills/tailor-resume/SKILL.md`.
3. Never commit personal `.docx`/`.pdf` resumes if you keep the repo public (`.gitignore` excludes them by default).
