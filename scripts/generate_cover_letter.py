"""Deterministic NPower-formatted Cover Letter DOCX and PDF generator from JSON."""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

DEFAULT_FONT = "Calibri"
NPOWER_BLUE = RGBColor(0x0B, 0x53, 0x94)
LINK_BLUE = RGBColor(0x11, 0x55, 0xCC)
INK_BLACK = RGBColor(0x00, 0x00, 0x00)


def add_hyperlink(
    paragraph: docx.text.paragraph.Paragraph,
    text: str,
    url: str,
    font_name: str,
    font_pt: float,
    color: RGBColor = LINK_BLUE,
) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")

    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), font_name)
    r_fonts.set(qn("w:hAnsi"), font_name)
    r_pr.append(r_fonts)

    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_pt * 2)))
    r_pr.append(sz)

    c = OxmlElement("w:color")
    c.set(qn("w:val"), f"{color[0]:02X}{color[1]:02X}{color[2]:02X}")
    r_pr.append(c)

    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(u)

    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_bottom_border(paragraph: docx.text.paragraph.Paragraph, color_hex: str = "0B5394", sz: str = "6") -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "3")
    bottom.set(qn("w:color"), color_hex)
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def style_run(
    run: docx.text.run.Run,
    font_name: str,
    size_pt: float = 10.5,
    bold: bool = False,
    color: RGBColor = INK_BLACK,
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.font.color.rgb = color


def build_cover_letter(data: dict[str, Any], out_docx: Path, font_name: str) -> None:
    doc = docx.Document()
    doc.styles["Normal"].font.name = font_name
    doc.styles["Normal"].font.size = Pt(10.5)

    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    usable_width = 7.0

    # Header: Centered Name + Contact matching Master_Resume.docx
    p_name = doc.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_name.paragraph_format.space_before = Pt(0)
    p_name.paragraph_format.space_after = Pt(2)
    style_run(p_name.add_run(data["name"]), font_name, size_pt=22.0, bold=True, color=NPOWER_BLUE)

    p_contact = doc.add_paragraph()
    p_contact.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_contact.paragraph_format.space_before = Pt(0)
    p_contact.paragraph_format.space_after = Pt(12)
    add_bottom_border(p_contact)

    for i, part in enumerate(data.get("contact_parts", [])):
        if i > 0:
            style_run(p_contact.add_run("  |  "), font_name, size_pt=10.0)
        if part.get("url"):
            add_hyperlink(p_contact, part["text"], part["url"], font_name, 10.0)
        else:
            style_run(p_contact.add_run(part["text"]), font_name, size_pt=10.0)

    # Recipient + Right-aligned Date
    p_rec = doc.add_paragraph()
    p_rec.paragraph_format.space_before = Pt(4)
    p_rec.paragraph_format.space_after = Pt(0)
    p_rec.paragraph_format.tab_stops.add_tab_stop(Inches(usable_width), WD_TAB_ALIGNMENT.RIGHT)
    recipient = data.get("recipient_title", "Hiring Team")
    date_str = data.get("date", "")
    line_txt = f"{recipient}\t{date_str}" if date_str else recipient
    style_run(p_rec.add_run(line_txt), font_name, size_pt=10.5, bold=True)

    for line in data.get("recipient_lines", []):
        p_addr = doc.add_paragraph()
        p_addr.paragraph_format.space_before = Pt(0)
        p_addr.paragraph_format.space_after = Pt(0)
        style_run(p_addr.add_run(line), font_name, size_pt=10.5)

    p_sal = doc.add_paragraph()
    p_sal.paragraph_format.space_before = Pt(12)
    p_sal.paragraph_format.space_after = Pt(8)
    style_run(p_sal.add_run(data.get("salutation", "Dear Hiring Team,")), font_name, size_pt=10.5, bold=True)

    for para_text in data.get("opening_paragraphs", []):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(8)
        p.paragraph_format.line_spacing = 1.12
        style_run(p.add_run(para_text), font_name, size_pt=10.5)

    for item in data.get("skill_bullets", []):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.first_line_indent = Inches(-0.15)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.10
        style_run(p.add_run("• "), font_name, size_pt=10.5)
        if item.get("lead"):
            style_run(p.add_run(item["lead"]), font_name, size_pt=10.5, bold=True)
        style_run(p.add_run(item["text"]), font_name, size_pt=10.5)

    for para_text in data.get("closing_paragraphs", []):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(8)
        p.paragraph_format.line_spacing = 1.12
        style_run(p.add_run(para_text), font_name, size_pt=10.5)

    p_sin = doc.add_paragraph()
    p_sin.paragraph_format.space_before = Pt(6)
    p_sin.paragraph_format.space_after = Pt(14)
    style_run(p_sin.add_run(data.get("sign_off", "Sincerely,")), font_name, size_pt=10.5)

    p_sig = doc.add_paragraph()
    p_sig.paragraph_format.space_before = Pt(0)
    p_sig.paragraph_format.space_after = Pt(0)
    style_run(p_sig.add_run(data["name"]), font_name, size_pt=10.5, bold=True)

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))


def find_soffice() -> str | None:
    found = shutil.which("soffice")
    if found:
        return found
    win_path = Path(r"C:\Program Files\LibreOffice\program\soffice.exe")
    return str(win_path) if win_path.exists() else None


def convert_to_pdf(docx_path: Path, out_dir: Path) -> Path:
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice (soffice.exe) not found for PDF conversion.")
    res = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(docx_path)],
        capture_output=True,
        text=True,
        check=False,
    )
    if res.returncode != 0:
        raise RuntimeError(f"LibreOffice conversion failed: {res.stderr or res.stdout}")
    pdf_path = out_dir / f"{docx_path.stem}.pdf"
    if not pdf_path.exists():
        raise RuntimeError(f"Expected PDF was not produced at {pdf_path}")
    return pdf_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate NPower-formatted Cover Letter DOCX and PDF from JSON.")
    parser.add_argument("--input", required=True, help="Path to cover letter JSON payload.")
    parser.add_argument("--output-docx", required=True, help="Output .docx path.")
    parser.add_argument("--font", default=DEFAULT_FONT, help="Font family (default: Calibri).")
    parser.add_argument("--no-pdf", action="store_true", help="Skip LibreOffice PDF conversion.")
    args = parser.parse_args()

    with open(args.input, encoding="utf-8") as f:
        data = json.load(f)

    out_docx = Path(args.output_docx).resolve()
    build_cover_letter(data, out_docx, args.font)
    print(f"Generated DOCX: {out_docx}")

    if not args.no_pdf:
        pdf_path = convert_to_pdf(out_docx, out_docx.parent)
        print(f"Generated PDF:  {pdf_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
