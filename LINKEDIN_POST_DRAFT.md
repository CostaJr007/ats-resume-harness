# LinkedIn Post Draft

When I use AI to tailor a resume for a job posting, I don't let the model edit Word files directly or guess formatting.

I put together a small open-source setup (`ats-resume-harness`) that splits the workflow into clear steps:
- A local profile and project catalog as the source of truth (so no tools or metrics get invented)
- A JSON-to-DOCX/PDF generator (`python-docx` + LibreOffice headless) with no tables or text boxes
- A validation script (`validate_ats.py`) that checks the `.docx` XML and compares extracted text across `PyMuPDF`, `pdfplumber`, and `pypdf` to make sure nothing drops characters or splits a job across pages.

Repo: https://github.com/CostaJr007/ats-resume-harness

#Python #DataEngineering #ATS #Resume #OttawaTech
