"""
document_generator.py
Rule-based .docx generation using python-docx.
All formatting is deterministic — no AI/LLM involved.
"""

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy
import io


# ──────────────────────────────────────────────
# Helper utilities
# ──────────────────────────────────────────────

def set_run_font(run, family: str, size_pt: float, bold: bool = False,
                 italic: bool = False, all_caps: bool = False):
    run.font.name = family
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.all_caps = all_caps


def set_paragraph_spacing(para, space_after_pt: float, line_spacing: float):
    pf = para.paragraph_format
    pf.space_after = Pt(space_after_pt)
    pf.space_before = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    # python-docx expects a plain float for MULTIPLE rule
    pf.line_spacing = line_spacing


def set_paragraph_alignment(para, align: str):
    mapping = {
        "left":    WD_ALIGN_PARAGRAPH.LEFT,
        "center":  WD_ALIGN_PARAGRAPH.CENTER,
        "right":   WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    para.alignment = mapping.get(align.lower(), WD_ALIGN_PARAGRAPH.LEFT)


def add_page_break(doc: Document):
    doc.add_page_break()


def make_element(tag):
    return OxmlElement(tag)


# ──────────────────────────────────────────────
# Page setup
# ──────────────────────────────────────────────

def apply_page_setup(section, page_setup: dict):
    section.left_margin   = Inches(float(page_setup.get("leftMargin",   1.25)))
    section.right_margin  = Inches(float(page_setup.get("rightMargin",  0.75)))
    section.top_margin    = Inches(float(page_setup.get("topMargin",    1.0)))
    section.bottom_margin = Inches(float(page_setup.get("bottomMargin", 1.5)))


# ──────────────────────────────────────────────
# Default paragraph style
# ──────────────────────────────────────────────

def apply_default_style(doc: Document, formatting: dict):
    style = doc.styles["Normal"]
    font = style.font
    font.name  = formatting.get("fontFamily", "Times New Roman")
    font.size  = Pt(float(formatting.get("fontSize", 12)))

    pf = style.paragraph_format
    pf.space_after = Pt(float(formatting.get("paragraphSpacingAfter", 9)))
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = float(formatting.get("lineSpacing", 1.5))


# ──────────────────────────────────────────────
# Header & Footer
# ──────────────────────────────────────────────

def apply_header(section, header_footer: dict, formatting: dict):
    header_text = header_footer.get("headerText", "").strip()
    if not header_text:
        return
    section.different_first_page_header_footer = False
    header = section.header
    para = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    para.clear()
    run = para.add_run(header_text)
    set_run_font(run, formatting.get("fontFamily", "Times New Roman"),
                 float(formatting.get("fontSize", 12)))
    para.alignment = WD_ALIGN_PARAGRAPH.RIGHT


def apply_footer(section, header_footer: dict, formatting: dict):
    footer_type = header_footer.get("footerType", "none")
    font_family = formatting.get("fontFamily", "Times New Roman")
    font_size   = float(formatting.get("fontSize", 12))

    footer = section.footer
    para = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    para.clear()

    if footer_type == "custom":
        custom_text = header_footer.get("footerCustomText", "")
        run = para.add_run(custom_text)
        set_run_font(run, font_family, font_size)
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    elif footer_type == "page_number":
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Each field part must live in its own <w:r> to be valid OOXML
        def make_run_with_elem(parent_p, elem):
            r = OxmlElement("w:r")
            # Copy run properties (font) onto each run
            rpr = OxmlElement("w:rPr")
            rFonts = OxmlElement("w:rFonts")
            rFonts.set(qn("w:ascii"), font_family)
            rFonts.set(qn("w:hAnsi"), font_family)
            rpr.append(rFonts)
            sz = OxmlElement("w:sz")
            sz.set(qn("w:val"), str(int(font_size * 2)))
            rpr.append(sz)
            r.append(rpr)
            r.append(elem)
            parent_p._p.append(r)

        fldChar_begin = OxmlElement("w:fldChar")
        fldChar_begin.set(qn("w:fldCharType"), "begin")
        make_run_with_elem(para, fldChar_begin)

        instrText = OxmlElement("w:instrText")
        instrText.set(qn("xml:space"), "preserve")
        instrText.text = " PAGE "
        make_run_with_elem(para, instrText)

        fldChar_end = OxmlElement("w:fldChar")
        fldChar_end.set(qn("w:fldCharType"), "end")
        make_run_with_elem(para, fldChar_end)


# ──────────────────────────────────────────────
# Chapter title
# ──────────────────────────────────────────────

def add_chapter_title(doc: Document, chapter_number: int,
                      chapter_title: str, chapter_style: dict,
                      formatting: dict):
    font_family  = formatting.get("fontFamily", "Times New Roman")
    chapter_fmt  = chapter_style.get("chapterNumberFormat", "Chapter - X")
    ch_num_size  = float(chapter_style.get("chapterNumberFontSize", 12))
    ch_title_size = float(chapter_style.get("chapterTitleFontSize", 14))
    ch_title_caps = chapter_style.get("chapterTitleAllCaps", True)

    # Chapter number line (top-right)
    num_text = chapter_fmt.replace("X", str(chapter_number))
    num_para = doc.add_paragraph()
    num_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = num_para.add_run(num_text)
    set_run_font(run, font_family, ch_num_size, bold=True)
    set_paragraph_spacing(num_para, 0, 1.0)

    # Chapter title (centered, all caps)
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title_para.add_run(chapter_title.upper() if ch_title_caps else chapter_title)
    set_run_font(run, font_family, ch_title_size, bold=True, all_caps=False)
    set_paragraph_spacing(title_para,
                          float(formatting.get("paragraphSpacingAfter", 9)),
                          float(formatting.get("lineSpacing", 1.5)))


# ──────────────────────────────────────────────
# Section / subsection headings
# ──────────────────────────────────────────────

def add_section_heading(doc: Document, number: str, text: str,
                        heading_style: dict, formatting: dict, level: int = 1):
    font_family = formatting.get("fontFamily", "Times New Roman")
    size = float(heading_style.get("sectionFontSize", 13)) if level == 1 \
           else float(heading_style.get("subsectionFontSize", 12))

    para = doc.add_paragraph()
    run = para.add_run(f"{number}  {text}")
    set_run_font(run, font_family, size, bold=True)
    set_paragraph_spacing(para,
                          float(formatting.get("paragraphSpacingAfter", 9)),
                          float(formatting.get("lineSpacing", 1.5)))


# ──────────────────────────────────────────────
# Body paragraph
# ──────────────────────────────────────────────

def add_body_paragraph(doc: Document, text: str, formatting: dict):
    font_family = formatting.get("fontFamily", "Times New Roman")
    font_size   = float(formatting.get("fontSize", 12))
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = para.add_run(text)
    set_run_font(run, font_family, font_size)
    set_paragraph_spacing(para,
                          float(formatting.get("paragraphSpacingAfter", 9)),
                          float(formatting.get("lineSpacing", 1.5)))
    return para


# ──────────────────────────────────────────────
# Preliminary section pages
# ──────────────────────────────────────────────

PRELIMINARY_META = {
    "declaration":      ("DECLARATION",      "I hereby declare that the work presented in this document is original and has not been submitted elsewhere for any degree or diploma."),
    "certificate":      ("CERTIFICATE",      "This is to certify that the work incorporated in this document has been carried out under our supervision and is a record of the original work."),
    "acknowledgement":  ("ACKNOWLEDGEMENT",  "I would like to express my sincere gratitude to all those who supported and guided me throughout this work."),
    "abstract":         ("ABSTRACT",         "This document presents a structured and formatted report. The formatting is applied using a rule-based system — no AI is involved."),
    "tableOfContents":  ("TABLE OF CONTENTS","(Table of Contents — generated automatically by the document formatter)"),
    "listOfTables":     ("LIST OF TABLES",   "(List of Tables — populated based on inserted tables in the document)"),
    "listOfFigures":    ("LIST OF FIGURES",  "(List of Figures — populated based on inserted figures in the document)"),
    "listOfAbbreviations": ("LIST OF ABBREVIATIONS", "(List of Abbreviations — add your abbreviations here)"),
    "references":       ("REFERENCES",       "(References section — cite your sources here in the required format)"),
    "appendix":         ("APPENDIX",         "(Appendix — supplementary material goes here)"),
    "annexure":         ("ANNEXURE",         "(Annexure — additional supporting documents go here)"),
}


def add_preliminary_section(doc: Document, key: str,
                             chapter_style: dict, formatting: dict):
    meta = PRELIMINARY_META.get(key)
    if not meta:
        return
    heading, placeholder_text = meta

    font_family   = formatting.get("fontFamily", "Times New Roman")
    title_size    = float(chapter_style.get("chapterTitleFontSize", 14))
    body_size     = float(formatting.get("fontSize", 12))
    line_spacing  = float(formatting.get("lineSpacing", 1.5))
    space_after   = float(formatting.get("paragraphSpacingAfter", 9))

    # Heading
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = para.add_run(heading)
    set_run_font(run, font_family, title_size, bold=True)
    set_paragraph_spacing(para, space_after, line_spacing)

    # Placeholder body
    body = doc.add_paragraph()
    body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = body.add_run(placeholder_text)
    set_run_font(run, font_family, body_size)
    set_paragraph_spacing(body, space_after, line_spacing)


# ──────────────────────────────────────────────
# Title / cover page
# ──────────────────────────────────────────────

def add_cover_page(doc: Document, content: dict,
                   chapter_style: dict, formatting: dict):
    font_family  = formatting.get("fontFamily", "Times New Roman")
    title_size   = float(chapter_style.get("chapterTitleFontSize", 14))
    body_size    = float(formatting.get("fontSize", 12))
    line_spacing = float(formatting.get("lineSpacing", 1.5))
    space_after  = float(formatting.get("paragraphSpacingAfter", 9))

    # Spacer
    for _ in range(4):
        sp = doc.add_paragraph()
        set_paragraph_spacing(sp, 0, 1.0)

    # Title
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title_para.add_run(content.get("title", "Untitled Document").upper())
    set_run_font(run, font_family, title_size, bold=True)
    set_paragraph_spacing(title_para, space_after * 2, line_spacing)

    # Student info
    for label, key in [("Submitted by", None),
                        ("Name", "studentName"),
                        ("Enrollment No.", "enrollmentNumber")]:
        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if key:
            run = para.add_run(f"{label}: {content.get(key, '')}")
        else:
            run = para.add_run(label)
        set_run_font(run, font_family, body_size, bold=(key is None))
        set_paragraph_spacing(para, space_after, line_spacing)


# ──────────────────────────────────────────────
# Main generator
# ──────────────────────────────────────────────

def generate_document(payload: dict) -> bytes:
    page_setup     = payload.get("pageSetup", {})
    formatting     = payload.get("formatting", {})
    chapter_style  = payload.get("chapterStyle", {})
    heading_style  = payload.get("headingStyle", {})
    tables_figures = payload.get("tablesFigures", {})
    header_footer  = payload.get("headerFooter", {})
    page_numbering = payload.get("pageNumbering", {})
    structure      = payload.get("structure", {})
    content        = payload.get("content", {})

    doc = Document()

    # ── Page setup
    section = doc.sections[0]
    apply_page_setup(section, page_setup)

    # ── Default style
    apply_default_style(doc, formatting)

    # ── Cover / title page
    add_cover_page(doc, content, chapter_style, formatting)
    add_page_break(doc)

    # ── Apply header + footer
    apply_header(section, header_footer, formatting)
    apply_footer(section, header_footer, formatting)

    # ── Preliminary sections (roman page numbers conceptually)
    preliminary_keys = [
        "declaration", "certificate", "acknowledgement", "abstract",
        "tableOfContents", "listOfTables", "listOfFigures", "listOfAbbreviations",
    ]
    for key in preliminary_keys:
        if structure.get(key, False):
            add_preliminary_section(doc, key, chapter_style, formatting)
            add_page_break(doc)

    # ── Body / Chapters
    if structure.get("chapters", True):
        body_text = content.get("bodyText", "").strip()

        # Split body text into chapters/sections by blank lines
        # Each paragraph separated by double newlines is a new "block"
        blocks = [b.strip() for b in body_text.split("\n\n") if b.strip()]

        chapter_counter = 0
        section_counter = 0
        subsection_counter = 0

        for block in blocks:
            lines = block.split("\n")
            first_line = lines[0].strip()

            # Detect chapter marker: lines starting with "# "
            if first_line.startswith("# "):
                chapter_counter += 1
                section_counter = 0
                subsection_counter = 0
                chapter_title = first_line[2:].strip()
                add_page_break(doc)
                add_chapter_title(doc, chapter_counter, chapter_title,
                                  chapter_style, formatting)
                # Remaining lines as body
                for line in lines[1:]:
                    if line.strip():
                        add_body_paragraph(doc, line.strip(), formatting)

            # Detect section marker: lines starting with "## "
            elif first_line.startswith("## "):
                section_counter += 1
                subsection_counter = 0
                heading_text = first_line[3:].strip()
                num = f"{chapter_counter}.{section_counter}"
                add_section_heading(doc, num, heading_text,
                                    heading_style, formatting, level=1)
                for line in lines[1:]:
                    if line.strip():
                        add_body_paragraph(doc, line.strip(), formatting)

            # Detect subsection marker: lines starting with "### "
            elif first_line.startswith("### "):
                subsection_counter += 1
                heading_text = first_line[4:].strip()
                num = f"{chapter_counter}.{section_counter}.{subsection_counter}"
                add_section_heading(doc, num, heading_text,
                                    heading_style, formatting, level=2)
                for line in lines[1:]:
                    if line.strip():
                        add_body_paragraph(doc, line.strip(), formatting)

            # Plain body paragraph
            else:
                full_block = " ".join(lines)
                add_body_paragraph(doc, full_block, formatting)

    # ── References
    if structure.get("references", False):
        add_page_break(doc)
        add_preliminary_section(doc, "references", chapter_style, formatting)

    # ── Appendix
    if structure.get("appendix", False):
        add_page_break(doc)
        add_preliminary_section(doc, "appendix", chapter_style, formatting)

    # ── Annexure
    if structure.get("annexure", False):
        add_page_break(doc)
        add_preliminary_section(doc, "annexure", chapter_style, formatting)

    # ── Save to bytes buffer
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.read()
