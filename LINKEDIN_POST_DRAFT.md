# LinkedIn Post Draft (English)

Most people use AI to write resumes by pasting a job description into a chat box and hoping it doesn't hallucinate skills or break formatting.

I treated it as a **Harness Engineering** problem instead.

I built an open-source, deterministic resume & cover-letter harness that separates:
1. **Context Grounding:** A verified `Master_Profile.md` and `Projects_Catalog.md` as the single source of truth.
2. **Guardrails:** Explicit rules banning invented tools, private repo links, and generic "AI slop" phrasing.
3. **Deterministic Rendering:** Structured JSON -> `python-docx` -> headless LibreOffice PDF (zero tables, zero text boxes, zero orphaned hyperlinks).
4. **Multi-Parser ATS Gate:** `validate_ats.py` checks 100% character parity across **three** independent PDF parsers (`PyMuPDF`, `pdfplumber`, `pypdf`), embedded fonts, and zero split job blocks across page breaks.

If you're building AI workflows for documents, reliability comes from the harness around the model—not just the prompt.

Repo: https://github.com/CostaJr007/ats-resume-harness

#HarnessEngineering #DataEngineering #Python #AI #CareerTech #OttawaTech
