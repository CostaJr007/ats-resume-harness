# LinkedIn Post Draft

I treated resume tailoring as a Harness Engineering problem.

When I use AI to adapt my resume for a job posting, I don't let the model edit Word files directly or guess formatting. Instead, I put deterministic guardrails and tooling around it in an open-source setup (`ats-resume-harness`):

- Context Grounding: a local profile and project catalog as the single source of truth so no tools or metrics get invented
- Rules & Skill Pipeline: `.agents/skills/tailor-resume/SKILL.md` + `GEMINI.md` enforcing plain language, reverse chronological order, and blocked private repo links
- DOCX / PDF Build: a JSON-to-DOCX/PDF script (`python-docx` + LibreOffice headless) with no tables or text boxes
- 3-Parser ATS Gate: `validate_ats.py` checks the Word XML, verifies chronological order from JSON, and compares extracted text across `PyMuPDF`, `pdfplumber`, and `pypdf` to catch dropped characters or split job blocks across pages.

The model handles the writing; the harness handles facts, layout, and verification.

Repo: https://github.com/CostaJr007/ats-resume-harness

#HarnessEngineering #DataEngineering #Python #AI #ATS #OttawaTech
