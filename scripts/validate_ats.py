"""Comprehensive ATS readiness, multi-parser extraction, and layout validator for DOCX and PDF resumes."""

from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
import zipfile
from pathlib import Path
from typing import Any
import xml.etree.ElementTree as ET

import docx
import pdfplumber
import pymupdf
from pypdf import PdfReader


PLACEHOLDER_RE = re.compile(r"\[[^\]]*(?:to be added|placeholder|todo|tbd)[^\]]*\]", re.IGNORECASE)
ALLOWED_SYMBOL_CHARS = set("•●—–−×≈·’‘“”")
# Optional default private repo path fragments to block; override with --private-slugs slug1,slug2
PRIVATE_REPO_SLUGS: tuple[str, ...] = ()
MONTH_MAP = {
    "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
    "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6, "jul": 7, "july": 7,
    "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
}


def parse_end_sort_key(date_str: str) -> tuple[int, int] | None:
    """Parse end date from a resume date string for reverse-chronological validation."""
    if not date_str:
        return None
    low = date_str.lower()
    if "present" in low or "current" in low:
        return (9999, 12)
    parts = re.split(r"\s*[–—-]\s*|\s+to\s+", low)
    end_part = parts[-1].strip()
    m_year = re.search(r"\b((?:19|20)\d{2})\b", end_part)
    if not m_year:
        all_years = re.findall(r"\b((?:19|20)\d{2})\b", low)
        if not all_years:
            return None
        year = int(all_years[-1])
    else:
        year = int(m_year.group(1))
    month = 12
    for name, num in MONTH_MAP.items():
        if re.search(rf"\b{name}\b", end_part):
            month = num
            break
    return (year, month)


def check_reverse_chronological(payload: dict[str, Any]) -> list[str]:
    """Ensure experience entries are ordered most-recent-first (by end date)."""
    issues: list[str] = []
    prev_key: tuple[int, int] | None = None
    prev_title = ""
    prev_dates = ""
    for item in payload.get("experience", []):
        dates = item.get("dates", "")
        title = item.get("title", "")
        key = parse_end_sort_key(dates)
        if key is not None and prev_key is not None and key > prev_key:
            issues.append(
                f"Chronological order issue in experience: {title!r} ({dates}) ends after {prev_title!r} ({prev_dates})."
            )
        if key is not None:
            prev_key = key
            prev_title = title
            prev_dates = dates
    return issues
EXPECTED_NPOWER_HEADINGS = [
    "PROFESSIONAL SUMMARY",
    "PROFESSIONAL EXPERIENCE",
    "PROJECTS",
    "TECHNICAL SKILLS",
    "EDUCATION & CERTIFICATIONS",
]


def norm_alnum(text: str) -> str:
    return "".join(ch for ch in unicodedata.normalize("NFKC", text).lower() if ch.isalnum())


def validate_docx(docx_path: Path, private_slugs: tuple[str, ...] = PRIVATE_REPO_SLUGS) -> tuple[list[str], str]:
    issues: list[str] = []
    d = docx.Document(str(docx_path))

    if len(d.tables) > 0:
        issues.append(f"DOCX contains {len(d.tables)} table(s); avoid tables for strict ATS parsing.")

    sec = d.sections[0]
    hdr_txt = "".join(p.text.strip() for p in sec.header.paragraphs)
    ftr_txt = "".join(p.text.strip() for p in sec.footer.paragraphs)
    if hdr_txt or ftr_txt:
        issues.append("DOCX has non-empty header or footer text; ATS parsers often skip headers/footers.")

    imgs = [r for r in d.part.rels.values() if "image" in r.reltype]
    if imgs:
        issues.append(f"DOCX contains {len(imgs)} embedded image(s).")

    # Inspect raw WordprocessingML XML for textboxes, drawings, multi-column sections, orphaned/private links
    ns = {
        "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    with zipfile.ZipFile(docx_path) as zf:
        xml_bytes = zf.read("word/document.xml")
        root = ET.fromstring(xml_bytes)

        if root.findall(".//w:txbxContent", ns):
            issues.append("DOCX contains Word text boxes (w:txbxContent), which many ATS parsers ignore or scramble.")
        if root.findall(".//w:drawing", ns) or root.findall(".//w:pict", ns):
            issues.append("DOCX contains embedded drawings/shapes (w:drawing/w:pict).")
        for cols in root.findall(".//w:cols", ns):
            num = cols.attrib.get(f"{{{ns['w']}}}num")
            if num and int(num) > 1:
                issues.append(f"DOCX uses {num}-column section layout; single-column is required for ATS safety.")

        xml_str = xml_bytes.decode("utf-8", errors="replace")
        for rid, rel in d.part.rels.items():
            if "hyperlink" in rel.reltype:
                if rid not in xml_str:
                    issues.append(f"Orphaned hyperlink relationship {rid} -> {rel.target_ref}")
                target_lower = str(rel.target_ref).lower()
                for slug in private_slugs:
                    if slug and slug.lower() in target_lower:
                        issues.append(f"Private GitHub repository link exposed in DOCX: {rel.target_ref}")

    paragraphs_text = [p.text.strip() for p in d.paragraphs if p.text.strip()]
    found_headings = [t for t in paragraphs_text if t in EXPECTED_NPOWER_HEADINGS]
    if found_headings != EXPECTED_NPOWER_HEADINGS:
        issues.append(
            f"Section headings {found_headings} do not match expected NPower order {EXPECTED_NPOWER_HEADINGS}."
        )

    full_text = "\n".join(p.text for p in d.paragraphs)
    for m in PLACEHOLDER_RE.findall(full_text):
        issues.append(f"Found placeholder text in DOCX: {m}")

    return issues, full_text


def validate_pdf(
    pdf_path: Path,
    docx_text: str,
    expected_pages: int | None,
    payload: dict[str, Any] | None = None,
) -> list[str]:
    issues: list[str] = []
    doc = pymupdf.open(str(pdf_path))
    num_pages = len(doc)
    print(f"PDF Pages: {num_pages}")

    if expected_pages is not None and num_pages != expected_pages:
        issues.append(f"Expected {expected_pages} page(s), got {num_pages} page(s).")

    # 1. Verify all fonts are actually embedded with non-empty font streams
    font_names: list[str] = []
    seen_xrefs: set[int] = set()
    for page in doc:
        for f in page.get_fonts():
            xref = f[0]
            if xref not in seen_xrefs:
                seen_xrefs.add(xref)
                name, _ext, _kind, content = doc.extract_font(xref)
                font_names.append(name)
                if not content:
                    issues.append(f"Font not embedded in PDF: {name}")
    print(f"Embedded Fonts: {sorted(font_names)}")

    # 2. Verify printable margin bounds across all spans
    for pidx, page in enumerate(doc):
        for block in page.get_text("dict").get("blocks", []):
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    txt = span.get("text", "").strip()
                    if not txt:
                        continue
                    x0, y0, x1, y1 = span["bbox"]
                    if x0 < 30 or x1 > page.rect.width - 30 or y0 < 30 or y1 > page.rect.height - 30:
                        issues.append(f"Page {pidx + 1} span outside printable margins ({x0:.1f},{y0:.1f},{x1:.1f},{y1:.1f}): {txt[:40]!r}")

    # 3. Extract text with THREE independent parsers (pymupdf, pdfplumber, pypdf) to simulate diverse ATS engines
    pymupdf_pages = [page.get_text("text") for page in doc]

    plumber_pages: list[str] = []
    page_lines: list[list[str]] = []
    with pdfplumber.open(str(pdf_path)) as pp:
        for idx, page in enumerate(pp.pages):
            raw = page.extract_text() or ""
            plumber_pages.append(raw)
            lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
            page_lines.append(lines)
            print(f"  Page {idx + 1} (pdfplumber): {len(lines)} lines | First: {lines[0][:75] if lines else ''} | Last: {lines[-1][:75] if lines else ''}")

    reader = PdfReader(str(pdf_path))
    pypdf_pages = [p.extract_text() or "" for p in reader.pages]

    docx_norm = norm_alnum(docx_text)
    for engine_name, engine_pages in [
        ("PyMuPDF", pymupdf_pages),
        ("pdfplumber", plumber_pages),
        ("pypdf (stream ATS)", pypdf_pages),
    ]:
        engine_norm = norm_alnum("".join(engine_pages))
        if engine_norm != docx_norm:
            issues.append(f"Text parity mismatch between DOCX and {engine_name} PDF extraction (docx={len(docx_norm)} vs pdf={len(engine_norm)} alnum chars).")
        else:
            print(f"  [OK] {engine_name}: 100% character parity with DOCX ({len(engine_norm)} alnum chars)")

    # 4. Verify contact details appear on Page 1 in all parsers & check token separation on tabbed lines
    p1_pypdf = pypdf_pages[0] if pypdf_pages else ""
    if payload and payload.get("contact_parts"):
        required_contacts = [p["text"] for p in payload["contact_parts"] if p.get("text")]
        for required_contact in required_contacts:
            if norm_alnum(required_contact) not in norm_alnum(p1_pypdf):
                issues.append(f"Contact field missing from Page 1 in pypdf extraction: {required_contact}")

    pypdf_full = "\n".join(pypdf_pages)
    if payload:
        # Check that skill categories are separated by whitespace from skill items in stream extraction
        for sk in payload.get("skills", []):
            cat = sk["category"]
            first_item = sk["items"].split(",")[0].strip().split()[0]
            glued = f"{cat}:{first_item}"
            if glued in pypdf_full:
                issues.append(f"pypdf glued skill category to first skill without space: {glued!r}")
        # Check that every experience, project, and education block stays whole on a single page (never split!)
        norm_pages = [norm_alnum(p) for p in pymupdf_pages]
        for sec_name in ("experience", "projects", "education", "volunteer"):
            for item in payload.get(sec_name, []):
                parts = (
                    [item.get("title", ""), item.get("company", ""), item.get("institution", ""), item.get("organization", "")]
                    + item.get("bullets", [])
                    + item.get("details", [])
                )
                matching_pages = [
                    i + 1 for i, npg in enumerate(norm_pages)
                    if all(norm_alnum(part) in npg for part in parts if part)
                ]
                if len(matching_pages) != 1:
                    issues.append(
                        f"Block {item.get('title')!r} ({sec_name}) split across pages or missing (complete match pages={matching_pages})."
                    )

    joined = "\n".join("\n".join(lines) for lines in page_lines)
    weird_chars = sorted({
        ch for ch in joined
        if ord(ch) > 127
        and ch not in ALLOWED_SYMBOL_CHARS
        and not unicodedata.category(ch).startswith("L")
    })
    if weird_chars:
        issues.append(
            f"Unexpected non-ASCII/private-use characters in PDF text: {[f'{c} (U+{ord(c):04X})' for c in weird_chars]}"
        )

    for m in PLACEHOLDER_RE.findall(joined):
        issues.append(f"Found placeholder text in PDF: {m}")

    # Check for orphan section headings at bottom of a page or mid-item bullet at top of next page
    for idx in range(len(page_lines) - 1):
        cur_lines = page_lines[idx]
        nxt_lines = page_lines[idx + 1]
        if cur_lines and cur_lines[-1].isupper() and len(cur_lines[-1]) < 45:
            issues.append(f"Page {idx + 1} ends with an orphaned section heading: {cur_lines[-1]!r}")
        if nxt_lines and (nxt_lines[0].startswith("•") or nxt_lines[0].startswith("●")):
            issues.append(
                f"Page {idx + 2} starts mid-item with a bullet ({nxt_lines[0][:60]!r}); a job or project block was split across pages."
            )

    return issues


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate DOCX and PDF resume for ATS readiness.")
    parser.add_argument("--docx", required=True, help="Path to .docx file.")
    parser.add_argument("--pdf", help="Path to .pdf file.")
    parser.add_argument("--input-json", help="Optional path to source JSON payload for block-integrity, order, and token checks.")
    parser.add_argument("--private-slugs", default="", help="Comma-separated private repo path fragments to block (e.g. /secret-repo,/internal-tool).")
    parser.add_argument("--expected-pages", type=int, default=None, help="Expected PDF page count.")
    args = parser.parse_args()

    extra_slugs = tuple(s.strip() for s in args.private_slugs.split(",") if s.strip())
    private_slugs = PRIVATE_REPO_SLUGS + extra_slugs

    payload = None
    if args.input_json:
        with open(args.input_json, encoding="utf-8") as f:
            payload = json.load(f)

    all_issues: list[str] = []
    docx_path = Path(args.docx)
    docx_issues, docx_text = validate_docx(docx_path, private_slugs=private_slugs)
    all_issues.extend(docx_issues)

    if args.pdf:
        pdf_path = Path(args.pdf)
        all_issues.extend(validate_pdf(pdf_path, docx_text, args.expected_pages, payload=payload))

    if payload:
        all_issues.extend(check_reverse_chronological(payload))

    if all_issues:
        print("\nATS VALIDATION FAILED:")
        for iss in all_issues:
            print(f"  - {iss}")
        return 1

    print("\nATS VALIDATION PASSED: 0 issues found across DOCX XML, PyMuPDF, pdfplumber, and pypdf.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
