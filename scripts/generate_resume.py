"""Deterministic ATS-safe DOCX and PDF resume generator matching NPower Canada Master_Resume.docx structure."""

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

COMPACT_PRESETS = {
    # Level 0 reproduces Master_Resume.docx proportions (0.75 in margins, 25pt name, 14pt sections, 10.5pt body)
    0: {"margin": 0.75, "name_pt": 25.0, "sec_pt": 14.0, "body_pt": 10.5, "line_space": 1.0, "before_sec": 10.0, "after_sec": 3.0, "before_item": 7.0, "before_bullet": 2.0, "skills_tab": 2.29},
    # Level 1 slightly tightens spacing/margins while preserving identical NPower visual hierarchy
    1: {"margin": 0.60, "name_pt": 22.0, "sec_pt": 13.0, "body_pt": 10.0, "line_space": 0.98, "before_sec": 8.0, "after_sec": 2.5, "before_item": 5.5, "before_bullet": 1.5, "skills_tab": 2.15},
    # Level 2 fits dense content onto 1 page cleanly
    2: {"margin": 0.50, "name_pt": 20.0, "sec_pt": 12.0, "body_pt": 9.5, "line_space": 0.95, "before_sec": 6.5, "after_sec": 2.0, "before_item": 4.5, "before_bullet": 1.0, "skills_tab": 2.00},
}


def add_hyperlink(
    paragraph: docx.text.paragraph.Paragraph,
    text: str,
    url: str,
    font_name: str,
    font_pt: float,
    color: RGBColor = LINK_BLUE,
) -> None:
    """Attach a clickable hyperlink run to a paragraph without leaving orphaned rels."""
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
    """Add NPower-style navy bottom rule under section headings."""
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color_hex)
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def style_run(
    run: docx.text.run.Run,
    font_name: str,
    size_pt: float,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = INK_BLACK,
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color


def add_section_heading(doc: docx.Document, title: str, font_name: str, cfg: dict[str, float]) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(cfg["before_sec"])
    p.paragraph_format.space_after = Pt(cfg["after_sec"])
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.keep_with_next = True
    add_bottom_border(p)
    r = p.add_run(title.upper())
    style_run(r, font_name, cfg["sec_pt"], bold=True, color=NPOWER_BLUE)


def add_bullet(
    doc: docx.Document,
    text: str,
    font_name: str,
    cfg: dict[str, float],
    space_before: float | None = None,
    keep_with_next: bool = False,
) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.25)
    p.paragraph_format.first_line_indent = Inches(-0.15)
    p.paragraph_format.space_before = Pt(cfg["before_bullet"] if space_before is None else space_before)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = cfg["line_space"]
    p.paragraph_format.keep_together = True
    p.paragraph_format.keep_with_next = keep_with_next
    r_bul = p.add_run("• ")
    style_run(r_bul, font_name, cfg["body_pt"], bold=False, color=INK_BLACK)
    r_txt = p.add_run(text)
    style_run(r_txt, font_name, cfg["body_pt"], color=INK_BLACK)


def add_title_date_row(
    doc: docx.Document,
    title: str,
    dates: str,
    usable_width_in: float,
    font_name: str,
    cfg: dict[str, float],
    keep_with_next: bool = True,
) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(cfg["before_item"])
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = cfg["line_space"]
    p.paragraph_format.keep_with_next = keep_with_next
    p.paragraph_format.keep_together = True
    p.paragraph_format.tab_stops.add_tab_stop(Inches(usable_width_in), WD_TAB_ALIGNMENT.RIGHT)
    r1 = p.add_run(f"{title} " if dates else title)
    style_run(r1, font_name, cfg["body_pt"], bold=True, color=INK_BLACK)
    if dates:
        r2 = p.add_run(f"\t{dates}")
        style_run(r2, font_name, cfg["body_pt"], bold=True, color=INK_BLACK)


def build_docx(data: dict[str, Any], out_docx: Path, compact_level: int, font_name: str) -> None:
    cfg = COMPACT_PRESETS[compact_level]
    doc = docx.Document()
    normal_style = doc.styles["Normal"]
    normal_style.font.name = font_name
    normal_style.font.size = Pt(cfg["body_pt"])

    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    m = cfg["margin"]
    sec.left_margin = Inches(m)
    sec.right_margin = Inches(m)
    sec.top_margin = Inches(m)
    sec.bottom_margin = Inches(m)
    usable_width = 8.5 - 2 * m - 0.04  # ~6.96 in at 0.75 margins, matching Master_Resume.docx

    # Header: Centered Name in #0B5394
    p_name = doc.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_name.paragraph_format.space_before = Pt(0)
    p_name.paragraph_format.space_after = Pt(0)
    p_name.paragraph_format.line_spacing = 1.0
    r_name = p_name.add_run(data["name"])
    style_run(r_name, font_name, cfg["name_pt"], bold=True, color=NPOWER_BLUE)

    # Header: Centered Contact Line
    p_contact = doc.add_paragraph()
    p_contact.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_contact.paragraph_format.space_before = Pt(0)
    p_contact.paragraph_format.space_after = Pt(2)
    p_contact.paragraph_format.line_spacing = 1.0
    parts = data.get("contact_parts", [])
    for idx, part in enumerate(parts):
        if idx > 0:
            r_sep = p_contact.add_run("  |  ")
            style_run(r_sep, font_name, cfg["body_pt"], color=INK_BLACK)
        if part.get("url"):
            add_hyperlink(p_contact, part["text"], part["url"], font_name, cfg["body_pt"], color=LINK_BLUE)
        else:
            r_c = p_contact.add_run(part["text"])
            style_run(r_c, font_name, cfg["body_pt"], color=INK_BLACK)

    # NPower Canada Master Resume section order
    section_order = data.get("section_order", ["summary", "experience", "projects", "skills", "education"])

    for sec_key in section_order:
        if sec_key == "summary" and data.get("summary"):
            add_section_heading(doc, "Professional Summary", font_name, cfg)
            for item in data["summary"]:
                add_bullet(doc, item, font_name, cfg, space_before=0.0)

        elif sec_key == "experience" and data.get("experience"):
            add_section_heading(doc, "Professional Experience", font_name, cfg)
            for exp in data["experience"]:
                add_title_date_row(doc, exp["title"], exp.get("dates", ""), usable_width, font_name, cfg, keep_with_next=True)
                p_sub = doc.add_paragraph()
                p_sub.paragraph_format.space_before = Pt(0)
                p_sub.paragraph_format.space_after = Pt(0)
                p_sub.paragraph_format.line_spacing = cfg["line_space"]
                p_sub.paragraph_format.keep_with_next = True
                r_sub = p_sub.add_run(exp["company"])
                style_run(r_sub, font_name, cfg["body_pt"], italic=False, color=INK_BLACK)
                bullets = exp.get("bullets", [])
                for bi, b in enumerate(bullets):
                    add_bullet(doc, b, font_name, cfg, keep_with_next=(bi == 0 and len(bullets) > 1))

        elif sec_key == "projects" and data.get("projects"):
            add_section_heading(doc, "Projects", font_name, cfg)
            for proj in data["projects"]:
                add_title_date_row(doc, proj["title"], proj.get("dates", ""), usable_width, font_name, cfg, keep_with_next=True)
                links = proj.get("links", [])
                if links:
                    p_lnk = doc.add_paragraph()
                    p_lnk.paragraph_format.space_before = Pt(0)
                    p_lnk.paragraph_format.space_after = Pt(0)
                    p_lnk.paragraph_format.line_spacing = cfg["line_space"]
                    p_lnk.paragraph_format.keep_with_next = True
                    for li, lnk in enumerate(links):
                        if li > 0:
                            r_sep = p_lnk.add_run("  |  ")
                            style_run(r_sep, font_name, cfg["body_pt"], color=INK_BLACK)
                        if lnk.get("url"):
                            add_hyperlink(p_lnk, lnk["text"], lnk["url"], font_name, cfg["body_pt"], color=LINK_BLUE)
                        else:
                            r_l = p_lnk.add_run(lnk["text"])
                            style_run(r_l, font_name, cfg["body_pt"], color=INK_BLACK)
                bullets = proj.get("bullets", [])
                for bi, b in enumerate(bullets):
                    add_bullet(doc, b, font_name, cfg, keep_with_next=(bi == 0 and len(bullets) > 1))

        elif sec_key == "skills" and data.get("skills"):
            add_section_heading(doc, "Technical Skills", font_name, cfg)
            tab_in = cfg["skills_tab"]
            for sk in data["skills"]:
                p_sk = doc.add_paragraph()
                p_sk.paragraph_format.left_indent = Inches(tab_in)
                p_sk.paragraph_format.first_line_indent = Inches(-tab_in)
                p_sk.paragraph_format.tab_stops.add_tab_stop(Inches(tab_in), WD_TAB_ALIGNMENT.LEFT)
                p_sk.paragraph_format.space_before = Pt(1.0)
                p_sk.paragraph_format.space_after = Pt(0)
                p_sk.paragraph_format.line_spacing = cfg["line_space"]
                p_sk.paragraph_format.keep_together = True
                r_cat = p_sk.add_run(f"{sk['category']}: ")
                style_run(r_cat, font_name, cfg["body_pt"], bold=True, color=INK_BLACK)
                r_itm = p_sk.add_run(f"\t{sk['items']}")
                style_run(r_itm, font_name, cfg["body_pt"], color=INK_BLACK)

        elif sec_key == "education" and data.get("education"):
            add_section_heading(doc, "Education & Certifications", font_name, cfg)
            for edu in data["education"]:
                has_sub = bool(edu.get("institution") or edu.get("details"))
                add_title_date_row(doc, edu["title"], edu.get("dates", ""), usable_width, font_name, cfg, keep_with_next=has_sub)
                if edu.get("institution"):
                    p_inst = doc.add_paragraph()
                    p_inst.paragraph_format.space_before = Pt(0)
                    p_inst.paragraph_format.space_after = Pt(0)
                    p_inst.paragraph_format.line_spacing = cfg["line_space"]
                    p_inst.paragraph_format.keep_with_next = bool(edu.get("details"))
                    r_inst = p_inst.add_run(edu["institution"])
                    style_run(r_inst, font_name, cfg["body_pt"], italic=False, color=INK_BLACK)
                details = edu.get("details", [])
                for di, det in enumerate(details):
                    add_bullet(doc, det, font_name, cfg, keep_with_next=(di == 0 and len(details) > 1))

        elif sec_key == "volunteer" and data.get("volunteer"):
            add_section_heading(doc, "Volunteer Experience", font_name, cfg)
            for vol in data["volunteer"]:
                add_title_date_row(doc, vol["title"], vol.get("dates", ""), usable_width, font_name, cfg, keep_with_next=True)
                p_org = doc.add_paragraph()
                p_org.paragraph_format.space_before = Pt(0)
                p_org.paragraph_format.space_after = Pt(0)
                p_org.paragraph_format.line_spacing = cfg["line_space"]
                p_org.paragraph_format.keep_with_next = True
                r_org = p_org.add_run(vol["organization"])
                style_run(r_org, font_name, cfg["body_pt"], italic=False, color=INK_BLACK)
                bullets = vol.get("bullets", [])
                for bi, b in enumerate(bullets):
                    add_bullet(doc, b, font_name, cfg, keep_with_next=(bi == 0 and len(bullets) > 1))

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))


def find_soffice() -> str | None:
    found = shutil.which("soffice")
    if found:
        return found
    win_path = Path(r"C:\Program Files\LibreOffice\program\soffice.exe")
    if win_path.exists():
        return str(win_path)
    return None


def convert_to_pdf(docx_path: Path, out_dir: Path) -> Path:
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice (soffice.exe) not found for PDF conversion.")
    cmd = [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(docx_path)]
    res = subprocess.run(cmd, capture_output=True, text=True, check=False)
    if res.returncode != 0:
        raise RuntimeError(f"LibreOffice conversion failed: {res.stderr or res.stdout}")
    pdf_path = out_dir / f"{docx_path.stem}.pdf"
    if not pdf_path.exists():
        raise RuntimeError(f"Expected PDF was not produced at {pdf_path}")
    return pdf_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate NPower-structured ATS-safe DOCX and PDF resume from JSON.")
    parser.add_argument("--input", required=True, help="Path to structured resume JSON.")
    parser.add_argument("--output-docx", required=True, help="Output .docx path.")
    parser.add_argument("--compact-level", type=int, default=0, choices=[0, 1, 2], help="Spacing/margin preset (0=Master 0.75in, 1=0.60in, 2=0.50in).")
    parser.add_argument("--font", default=DEFAULT_FONT, help="Font family (default: Calibri for clean Windows Word + LibreOffice PDF rendering).")
    parser.add_argument("--no-pdf", action="store_true", help="Skip LibreOffice PDF conversion.")
    args = parser.parse_args()

    with open(args.input, encoding="utf-8") as f:
        data = json.load(f)

    out_docx = Path(args.output_docx).resolve()
    build_docx(data, out_docx, args.compact_level, args.font)
    print(f"Generated DOCX: {out_docx}")

    if not args.no_pdf:
        pdf_path = convert_to_pdf(out_docx, out_docx.parent)
        print(f"Generated PDF:  {pdf_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
