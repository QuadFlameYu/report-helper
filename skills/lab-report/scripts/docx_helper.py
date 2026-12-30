#!/usr/bin/env python3
"""
Word (.docx) helper for the lab-report skill.

Features:
  1. build-template : Generate the upgraded 7-chapter reference-template.docx with cover page,
                      auto-updating TOC, refined academic typography, pure-white three-line tables,
                      borderless soft-gray code blocks, centered equations, and clean page numbering.
  2. init           : Initialize a clean .docx from a course template or reference-template.docx.
  3. inspect        : Audit structure, typography, captions, AI-isms, and export a numbered text/table dump.
  4. Reusable API   : add_cover_page, add_toc_page, add_heading, add_body, add_list_item,
                      add_three_line_table, add_code_block, add_equation, add_figure, add_caption.
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Sequence

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

SKILL_DIR = Path(__file__).resolve().parent.parent
DEFAULT_TEMPLATE_PATH = SKILL_DIR / "resources" / "reference-template.docx"

# High-signal AI-ism and leftover placeholder patterns for mechanical scanning
AI_PATTERNS: list[tuple[str, str]] = [
    ("元对话/提示词残留", r"按照约定|根据约定|根据用户要求|根据您的要求|按照您的指示|应您的要求|下面将为您|以下是为您|本报告旨在按照"),
    ("未完成占位符", r"\[此处[^\]]*\]|【此处[^】]*】|TODO|TBD|待补充|占位符|插入截图"),
    ("高频AI套话", r"随着科技的飞速发展|在当今数字化时代|综上所述|总而言之|受益匪浅|值得注意的是|显而易见|不难发现|毋庸置疑|不仅加深了.+?而且培养了"),
    ("残留Markdown符号", r"(^|\s)#{1,6}\s|\*\*[^*\n]{2,40}\*\*|```"),
]

# Sensitive local path / credential patterns for P3 hygiene checks
SENSITIVE_PATTERNS: list[tuple[str, str]] = [
    ("敏感本机路径", r"[A-Za-z]:\\Users\\[^\\\s\"'<>|]+|/Users/[^/\s\"'<>|]+|/home/[^/\s\"'<>|]+"),
    ("疑似密钥/Token", r"\b(?:sk-[A-Za-z0-9]{16,}|ghp_[A-Za-z0-9]{20,}|AKIA[0-9A-Z]{16}|Bearer\s+[A-Za-z0-9._\-]{16,})\b"),
    ("疑似硬编码凭据", r"(?i)\b(?:api_key|secret_key|access_token|password)\s*=\s*['\"][^'\"]{6,}['\"]"),
]


# ---------------------------------------------------------------------------
# Low-level XML styling utilities
# ---------------------------------------------------------------------------

def set_element_fonts(rPr, east_asia: str, western: str = "Times New Roman") -> None:
    """Explicitly bind East Asian and Western fonts so Word & WPS render identically."""
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), western)
    rFonts.set(qn("w:hAnsi"), western)
    rFonts.set(qn("w:cs"), western)
    rFonts.set(qn("w:eastAsia"), east_asia)


def set_style_font(
    style,
    east_asia: str,
    western: str = "Times New Roman",
    size_pt: float | None = None,
    bold: bool | None = None,
    color_rgb: tuple[int, int, int] = (0, 0, 0),
) -> None:
    style.font.name = western
    if size_pt is not None:
        style.font.size = Pt(size_pt)
    if bold is not None:
        style.font.bold = bold
    style.font.color.rgb = RGBColor(*color_rgb)
    rPr = style._element.get_or_add_rPr()
    set_element_fonts(rPr, east_asia=east_asia, western=western)


def set_run_font(
    run,
    east_asia: str = "宋体",
    western: str = "Times New Roman",
    size_pt: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color_rgb: tuple[int, int, int] | None = None,
    no_proof: bool = False,
) -> None:
    run.font.name = western
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color_rgb is not None:
        run.font.color.rgb = RGBColor(*color_rgb)
    rPr = run._r.get_or_add_rPr()
    set_element_fonts(rPr, east_asia=east_asia, western=western)
    if no_proof and rPr.find(qn("w:noProof")) is None:
        rPr.append(OxmlElement("w:noProof"))


def set_first_line_indent_chars(paragraph_or_style, chars: int = 2, fallback_pt: float = 24.0) -> None:
    """Set exact 2-character first-line indent (firstLineChars=200) plus twip fallback."""
    pPr = paragraph_or_style._element.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:firstLineChars"), str(chars * 100))
    ind.set(qn("w:firstLine"), str(int(round(fallback_pt * 20))))


def clear_first_line_indent(paragraph_or_style) -> None:
    pPr = paragraph_or_style._element.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:firstLineChars"), "0")
    ind.set(qn("w:firstLine"), "0")


def enable_update_fields_on_open(doc: Document) -> None:
    """Instruct Word to prompt updating TOC & page number fields automatically on open."""
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is None:
        el = OxmlElement("w:updateFields")
        el.set(qn("w:val"), "true")
        settings.append(el)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top_dxa: int = 80, bottom_dxa: int = 80, left_dxa: int = 120, right_dxa: int = 120) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for side, val in (("top", top_dxa), ("bottom", bottom_dxa), ("left", left_dxa), ("right", right_dxa)):
        el = tcMar.find(qn(f"w:{side}"))
        if el is None:
            el = OxmlElement(f"w:{side}")
            tcMar.append(el)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")


def set_cell_borders(cell, **borders: tuple[str, int, str]) -> None:
    """
    Set borders on a cell.
    borders kwargs: top/bottom/left/right -> (val, sz_eighths_pt, color_hex)
    e.g., top=("single", 12, "000000") where 12 = 1.5 pt, 6 = 0.75 pt, 4 = 0.5 pt.
    """
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for side, (val, sz, color) in borders.items():
        el = tcBorders.find(qn(f"w:{side}"))
        if el is None:
            el = OxmlElement(f"w:{side}")
            tcBorders.append(el)
        el.set(qn("w:val"), val)
        if val != "none":
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)


def set_table_borders_none(table) -> None:
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    tblBorders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        "</w:tblBorders>"
    )
    tblPr.append(tblBorders)


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def configure_section_page(section, show_page_number: bool = False, start_page: int | None = None) -> None:
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(2.54)
    section.right_margin = Cm(2.54)

    footer = section.footer
    footer.is_linked_to_previous = False
    for p in list(footer.paragraphs):
        p.text = ""

    if start_page is not None:
        sectPr = section._sectPr
        pgNumType = sectPr.find(qn("w:pgNumType"))
        if pgNumType is None:
            pgNumType = OxmlElement("w:pgNumType")
            sectPr.append(pgNumType)
        pgNumType.set(qn("w:start"), str(start_page))

    if show_page_number:
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        clear_first_line_indent(p)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)

        run = p.add_run()
        set_run_font(run, east_asia="宋体", western="Times New Roman", size_pt=9.5, color_rgb=(85, 85, 85))
        fldBegin = OxmlElement("w:fldChar")
        fldBegin.set(qn("w:fldCharType"), "begin")
        instrText = OxmlElement("w:instrText")
        instrText.set(qn("xml:space"), "preserve")
        instrText.text = " PAGE "
        fldSeparate = OxmlElement("w:fldChar")
        fldSeparate.set(qn("w:fldCharType"), "separate")
        fldEnd = OxmlElement("w:fldChar")
        fldEnd.set(qn("w:fldCharType"), "end")
        run._r.extend([fldBegin, instrText, fldSeparate, fldEnd])


# ---------------------------------------------------------------------------
# Document-level style setup & high-level builders
# ---------------------------------------------------------------------------

def configure_default_styles(doc: Document) -> None:
    """Apply the user's upgraded academic Word formatting specification."""
    enable_update_fields_on_open(doc)
    for section in doc.sections:
        configure_section_page(section, show_page_number=False)

    # Normal: 宋体 + Times New Roman, 小四 (12 pt), 首行缩进 2 字符, 1.5 倍行距 + 段后 6 pt 舒展呼吸感
    normal = doc.styles["Normal"]
    set_style_font(normal, east_asia="宋体", western="Times New Roman", size_pt=12, bold=False)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(6)
    set_first_line_indent_chars(normal, chars=2, fallback_pt=24.0)

    # Title: 黑体, 小二 (18 pt), 加粗居中 (for short reports without cover page)
    title_style = doc.styles["Title"]
    set_style_font(title_style, east_asia="黑体", western="Times New Roman", size_pt=18, bold=True)
    title_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_style.paragraph_format.space_before = Pt(0)
    title_style.paragraph_format.space_after = Pt(14)
    title_style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    clear_first_line_indent(title_style)
    pBdr = title_style._element.get_or_add_pPr().find(qn("w:pBdr"))
    if pBdr is not None:
        title_style._element.get_or_add_pPr().remove(pBdr)

    # Headings: H1 小三 (15 pt), H2 四号 (14 pt), H3 小四 (12 pt)
    heading_specs = [
        ("Heading 1", 15, 18, 8),
        ("Heading 2", 14, 12, 6),
        ("Heading 3", 12, 8, 4),
    ]
    for name, size_pt, before_pt, after_pt in heading_specs:
        st = doc.styles[name]
        set_style_font(st, east_asia="黑体", western="Times New Roman", size_pt=size_pt, bold=True)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        st.paragraph_format.space_before = Pt(before_pt)
        st.paragraph_format.space_after = Pt(after_pt)
        st.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        st.paragraph_format.line_spacing = 1.3
        st.paragraph_format.keep_with_next = True
        clear_first_line_indent(st)

    # CaptionStyle: 清爽五号 (10.5 pt), 宋体 + Times New Roman, 居中不加粗
    if "CaptionStyle" in doc.styles:
        cap = doc.styles["CaptionStyle"]
    else:
        cap = doc.styles.add_style("CaptionStyle", WD_STYLE_TYPE.PARAGRAPH)
    set_style_font(cap, east_asia="宋体", western="Times New Roman", size_pt=10.5, bold=False)
    cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(6)
    cap.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    clear_first_line_indent(cap)


def add_cover_page(
    doc: Document,
    course_name: str = "课程名称",
    experiment_title: str = "实验一：填写实验题目名称",
    student_id: str = "填写学号",
    student_name: str = "填写姓名",
    class_name: str = "填写班级",
    school_name: str = "XXXX大学XXXX学院",
    date_str: str = "202X 年 XX 月",
    banner_hint: str | None = "[可选：双击此处插入学校 Logo / 校名横幅图片]",
) -> None:
    """Build a crisp single-page academic cover page (never spilling onto page 2)."""
    if banner_hint:
        p_logo = doc.add_paragraph()
        clear_first_line_indent(p_logo)
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.space_before = Pt(12)
        p_logo.paragraph_format.space_after = Pt(42)
        r_logo = p_logo.add_run(banner_hint)
        set_run_font(r_logo, east_asia="宋体", western="Times New Roman", size_pt=10.5, color_rgb=(140, 140, 140))

    p_course = doc.add_paragraph()
    clear_first_line_indent(p_course)
    p_course.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_course.paragraph_format.space_before = Pt(24)
    p_course.paragraph_format.space_after = Pt(36)
    p_course.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    r_course = p_course.add_run(f"《{course_name}》实验报告")
    set_run_font(r_course, east_asia="黑体", western="Times New Roman", size_pt=24, bold=True)

    p_exp = doc.add_paragraph()
    clear_first_line_indent(p_exp)
    p_exp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_exp.paragraph_format.space_before = Pt(0)
    p_exp.paragraph_format.space_after = Pt(72)
    p_exp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    p_exp.paragraph_format.line_spacing = 1.4
    r_exp = p_exp.add_run(experiment_title)
    set_run_font(r_exp, east_asia="宋体", western="Times New Roman", size_pt=16, bold=False)

    # Centered underline metadata block
    meta_rows = [
        ("学  号", student_id),
        ("姓  名", student_name),
        ("班  级", class_name),
    ]
    tbl = doc.add_table(rows=len(meta_rows), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders_none(tbl)
    for r_idx, (label, val) in enumerate(meta_rows):
        row = tbl.rows[r_idx]
        set_row_cant_split(row)
        c0, c1 = row.cells[0], row.cells[1]
        c0.width = Cm(2.4)
        c1.width = Cm(5.4)
        c0.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
        c1.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
        set_cell_margins(c0, 110, 60, 40, 40)
        set_cell_margins(c1, 110, 60, 60, 60)
        set_cell_borders(c1, bottom=("single", 6, "333333"))

        p0 = c0.paragraphs[0]
        p1 = c1.paragraphs[0]
        clear_first_line_indent(p0)
        clear_first_line_indent(p1)
        p0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.space_after = Pt(0)
        p0.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        p1.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE

        r0 = p0.add_run(f"{label}：")
        set_run_font(r0, east_asia="宋体", western="Times New Roman", size_pt=14, bold=False)
        r1 = p1.add_run(val)
        set_run_font(r1, east_asia="宋体", western="Times New Roman", size_pt=14, bold=False)

    # Affiliation and date neatly anchored at bottom of page 1
    p_aff = doc.add_paragraph()
    clear_first_line_indent(p_aff)
    p_aff.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_aff.paragraph_format.space_before = Pt(126)
    p_aff.paragraph_format.space_after = Pt(12)
    p_aff.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    r_aff = p_aff.add_run(school_name)
    set_run_font(r_aff, east_asia="宋体", western="Times New Roman", size_pt=15, bold=False)

    p_date = doc.add_paragraph()
    clear_first_line_indent(p_date)
    p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_date.paragraph_format.space_before = Pt(0)
    p_date.paragraph_format.space_after = Pt(0)
    p_date.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    r_date = p_date.add_run(date_str)
    set_run_font(r_date, east_asia="宋体", western="Times New Roman", size_pt=13, bold=False)

    doc.add_page_break()


def add_toc_page(doc: Document, preview_entries: Sequence[tuple[int, str, str]] | None = None) -> None:
    """
    Insert a dedicated Table of Contents page with a real Word TOC field.
    If preview_entries [(level, text, page_hint), ...] is provided, render clean static preview lines
    below the TOC field note or inside the field result so the page looks great before updating in Word.
    """
    p_hdr = doc.add_paragraph()
    clear_first_line_indent(p_hdr)
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_hdr.paragraph_format.space_before = Pt(0)
    p_hdr.paragraph_format.space_after = Pt(14)
    p_hdr.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    r_hdr = p_hdr.add_run("目  录")
    set_run_font(r_hdr, east_asia="黑体", western="Times New Roman", size_pt=16, bold=True)

    # Real Word TOC field (updates automatically on open or via F9 / Right-click -> Update Field)
    p_toc = doc.add_paragraph()
    clear_first_line_indent(p_toc)
    p_toc.paragraph_format.space_before = Pt(0)
    p_toc.paragraph_format.space_after = Pt(6)
    p_toc.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE

    r_begin = p_toc.add_run()
    fldBegin = OxmlElement("w:fldChar")
    fldBegin.set(qn("w:fldCharType"), "begin")
    fldBegin.set(qn("w:dirty"), "true")
    r_begin._r.append(fldBegin)

    r_instr = p_toc.add_run()
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = ' TOC \\o "1-3" \\h \\z \\u '
    r_instr._r.append(instrText)

    r_sep = p_toc.add_run()
    fldSep = OxmlElement("w:fldChar")
    fldSep.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fldSep)

    r_tip = p_toc.add_run("（在 Word 中右键本区域选择「更新域」即可自动同步页码）")
    set_run_font(r_tip, east_asia="宋体", western="Times New Roman", size_pt=10.5, color_rgb=(120, 120, 120))

    r_end = p_toc.add_run()
    fldEnd = OxmlElement("w:fldChar")
    fldEnd.set(qn("w:fldCharType"), "end")
    r_end._r.append(fldEnd)

    # Optional clean static preview table (dot-leader feel) for visual reference
    if preview_entries:
        for level, text, page_hint in preview_entries:
            p = doc.add_paragraph()
            clear_first_line_indent(p)
            p.paragraph_format.left_indent = Cm(0.0 if level == 1 else 0.75)
            p.paragraph_format.space_before = Pt(3 if level == 1 else 1)
            p.paragraph_format.space_after = Pt(3 if level == 1 else 1)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE

            # Right-aligned dot leader tab stop at 15.8 cm
            pPr = p._element.get_or_add_pPr()
            tabs = OxmlElement("w:tabs")
            tab = OxmlElement("w:tab")
            tab.set(qn("w:val"), "right")
            tab.set(qn("w:leader"), "dot")
            tab.set(qn("w:pos"), str(int(15.8 * 567)))
            tabs.append(tab)
            pPr.append(tabs)

            r_txt = p.add_run(text)
            set_run_font(
                r_txt,
                east_asia="黑体" if level == 1 else "宋体",
                western="Times New Roman",
                size_pt=11.5 if level == 1 else 11,
                bold=(level == 1),
            )
            r_tab = p.add_run("\t")
            set_run_font(r_tab, east_asia="宋体", western="Times New Roman", size_pt=11)
            r_pg = p.add_run(page_hint)
            set_run_font(r_pg, east_asia="宋体", western="Times New Roman", size_pt=11)

    # Start main body on a new section with page numbers starting at 1
    body_sec = doc.add_section(WD_SECTION_START.NEW_PAGE)
    configure_section_page(body_sec, show_page_number=True, start_page=1)


def add_title(doc: Document, text: str):
    p = doc.add_paragraph(style="Title")
    run = p.add_run(text)
    set_run_font(run, east_asia="黑体", western="Times New Roman", size_pt=18, bold=True)
    clear_first_line_indent(p)
    return p


def add_heading(doc: Document, text: str, level: int = 1):
    level = max(1, min(3, level))
    style_name = f"Heading {level}"
    sizes = {1: 15, 2: 14, 3: 12}
    p = doc.add_paragraph(style=style_name)
    run = p.add_run(text)
    set_run_font(run, east_asia="黑体", western="Times New Roman", size_pt=sizes[level], bold=True)
    clear_first_line_indent(p)
    p.paragraph_format.keep_with_next = True
    return p


def add_subtask_heading(doc: Document, text: str):
    """Bold inline sub-group heading (e.g. '1. 基准实验任务') used inside section 2 实验内容."""
    p = doc.add_paragraph(style="Normal")
    clear_first_line_indent(p)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_run_font(run, east_asia="黑体", western="Times New Roman", size_pt=12, bold=True)
    return p


def add_body(doc: Document, text: str, indent: bool = True):
    p = doc.add_paragraph(style="Normal")
    run = p.add_run(text)
    set_run_font(run, east_asia="宋体", western="Times New Roman", size_pt=12, bold=False)
    if indent:
        set_first_line_indent_chars(p, chars=2, fallback_pt=24.0)
    else:
        clear_first_line_indent(p)
    return p


def add_caption(doc: Document, text: str, keep_with_next: bool = False):
    style_name = "CaptionStyle" if "CaptionStyle" in doc.styles else "Normal"
    p = doc.add_paragraph(style=style_name)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    clear_first_line_indent(p)
    p.paragraph_format.keep_with_next = keep_with_next
    run = p.add_run(text)
    set_run_font(run, east_asia="宋体", western="Times New Roman", size_pt=10.5, bold=False)
    return p


def add_equation(doc: Document, formula_text: str, eq_num: str | None = None):
    """Add a centered display equation with optional right-aligned equation number like (1)."""
    p = doc.add_paragraph()
    clear_first_line_indent(p)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE

    if eq_num:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pPr = p._element.get_or_add_pPr()
        tabs = OxmlElement("w:tabs")
        tab_c = OxmlElement("w:tab")
        tab_c.set(qn("w:val"), "center")
        tab_c.set(qn("w:pos"), str(int(7.9 * 567)))
        tab_r = OxmlElement("w:tab")
        tab_r.set(qn("w:val"), "right")
        tab_r.set(qn("w:pos"), str(int(15.8 * 567)))
        tabs.extend([tab_c, tab_r])
        pPr.append(tabs)

        p.add_run("\t")
        r_f = p.add_run(formula_text)
        set_run_font(r_f, east_asia="宋体", western="Cambria Math", size_pt=11.5, italic=True)
        p.add_run("\t")
        r_n = p.add_run(eq_num)
        set_run_font(r_n, east_asia="宋体", western="Times New Roman", size_pt=11)
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f = p.add_run(formula_text)
        set_run_font(r_f, east_asia="宋体", western="Cambria Math", size_pt=11.5, italic=True)
    return p


def add_three_line_table(
    doc: Document,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    caption: str | None = None,
    col_widths_cm: Sequence[float] | None = None,
    has_summary_row: bool = False,
):
    """
    Add a pure-white academic three-line table with optional centered caption ABOVE.
    - Top rule: 1.5 pt, header bottom rule: 0.75 pt, bottom rule: 1.5 pt, zero shading, zero vertical lines.
    - If has_summary_row=True, adds a crisp 0.5 pt rule above the last row and bolds it (e.g., 合计行).
    """
    if caption:
        add_caption(doc, caption, keep_with_next=True)

    ncols = len(headers)
    table = doc.add_table(rows=len(rows) + 1, cols=ncols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = col_widths_cm is None
    set_table_borders_none(table)

    all_rows = [headers, *rows]
    total_rows = len(all_rows)
    for r_idx, row_data in enumerate(all_rows):
        row = table.rows[r_idx]
        set_row_cant_split(row)
        is_header = r_idx == 0
        is_last = r_idx == total_rows - 1
        is_summary = has_summary_row and is_last and total_rows > 2
        if is_header:
            set_row_header(row)

        for c_idx, val in enumerate(row_data):
            cell = row.cells[c_idx]
            if col_widths_cm and c_idx < len(col_widths_cm):
                cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, 75, 75, 100, 100)

            borders: dict[str, tuple[str, int, str]] = {
                "left": ("none", 0, "auto"),
                "right": ("none", 0, "auto"),
            }
            if is_header:
                borders["top"] = ("single", 12, "000000")     # 1.5 pt
                borders["bottom"] = ("single", 6, "000000")   # 0.75 pt
            else:
                borders["top"] = ("single", 4, "000000") if is_summary else ("none", 0, "auto")
                borders["bottom"] = ("single", 12, "000000") if is_last else ("none", 0, "auto")
            set_cell_borders(cell, **borders)

            p = cell.paragraphs[0]
            clear_first_line_indent(p)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            # Keep first header row tied to row 1 so table doesn't split awkwardly
            if is_header:
                p.paragraph_format.keep_with_next = True
            run = p.add_run(str(val))
            set_run_font(
                run,
                east_asia="黑体" if (is_header or is_summary) else "宋体",
                western="Times New Roman",
                size_pt=10.5,
                bold=(is_header or is_summary),
            )

    p_after = doc.add_paragraph()
    clear_first_line_indent(p_after)
    p_after.paragraph_format.space_before = Pt(0)
    p_after.paragraph_format.space_after = Pt(4)
    p_after.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    return table


def add_code_block(doc: Document, code_text: str):
    """Add a clean borderless soft-gray code block in Consolas 9.5pt with no spellcheck."""
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders_none(table)

    cell = table.rows[0].cells[0]
    cell.width = Cm(15.6)
    set_cell_shading(cell, "EAEAEA")
    set_cell_margins(cell, 140, 140, 220, 180)
    no_bdr = ("none", 0, "auto")
    set_cell_borders(cell, top=no_bdr, bottom=no_bdr, left=no_bdr, right=no_bdr)

    lines = code_text.rstrip("\n").splitlines() or [""]
    for idx, line in enumerate(lines):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        clear_first_line_indent(p)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(line)
        set_run_font(
            run,
            east_asia="宋体",
            western="Consolas",
            size_pt=9.5,
            bold=False,
            no_proof=True,
        )

    p_after = doc.add_paragraph()
    clear_first_line_indent(p_after)
    p_after.paragraph_format.space_before = Pt(0)
    p_after.paragraph_format.space_after = Pt(4)
    p_after.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    return table


def add_figure(doc: Document, image_path: str | Path, caption: str, width_cm: float = 12.5):
    """Insert a centered figure with caption strictly BELOW the image."""
    p_img = doc.add_paragraph()
    clear_first_line_indent(p_img)
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(image_path), width=Cm(width_cm))
    add_caption(doc, caption, keep_with_next=False)
    return p_img


def add_figure_placeholder(doc: Document, placeholder_text: str, caption: str):
    """Placeholder box used inside reference-template.docx to demonstrate figure layout."""
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders_none(table)
    cell = table.rows[0].cells[0]
    cell.width = Cm(12.2)
    set_cell_shading(cell, "F8F8F8")
    set_cell_margins(cell, 320, 320, 180, 180)
    border = ("dashed", 6, "CCCCCC")
    set_cell_borders(cell, top=border, bottom=border, left=border, right=border)

    p = cell.paragraphs[0]
    clear_first_line_indent(p)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(placeholder_text)
    set_run_font(run, east_asia="宋体", western="Times New Roman", size_pt=10.5, color_rgb=(130, 130, 130))
    add_caption(doc, caption, keep_with_next=False)
    return table


# ---------------------------------------------------------------------------
# Subcommand implementations
# ---------------------------------------------------------------------------

def cmd_build_template(output_path: Path) -> None:
    doc = Document()
    configure_default_styles(doc)

    # Page 1: Single-page clean cover
    add_cover_page(
        doc,
        course_name="课程名称",
        experiment_title="实验一：填写具体实验题目名称",
        student_id="2024XXXXXX",
        student_name="填写姓名",
        class_name="填写班级",
        school_name="XXXX大学XXXX学院",
        date_str="202X 年 XX 月",
    )

    # Page 2: Auto-updating TOC page + preview outline matching rendered body pages
    toc_preview = [
        (1, "1 实验目的", "1"),
        (1, "2 实验内容", "1"),
        (1, "3 实验原理", "1"),
        (2, "3.1 核心机理与数学模型", "1"),
        (2, "3.2 系统或模型结构", "2"),
        (1, "4 实验环境与实验对象", "2"),
        (2, "4.1 实验环境", "2"),
        (2, "4.2 实验对象与数据预处理", "2"),
        (1, "5 实验过程与方案设计", "2"),
        (2, "5.1 基准方案构建", "2"),
        (2, "5.2 实验流程设计", "3"),
        (2, "5.3 控制变量对比与改进设计", "3"),
        (1, "6 实验结果与分析", "4"),
        (2, "6.1 基准实验结果", "4"),
        (2, "6.2 关键参数对比分析", "4"),
        (2, "6.3 改进方案与综合性能对比", "4"),
        (2, "6.4 典型案例与误差分析", "4"),
        (1, "7 实验总结与思考", "4"),
        (2, "7.1 实验结论", "4"),
        (2, "7.2 实验局限", "5"),
        (2, "7.3 改进思路", "5"),
    ]
    add_toc_page(doc, preview_entries=toc_preview)

    # Main Body (Section 2, page numbering starts at 1)
    # Chapter 1
    add_heading(doc, "1 实验目的", level=1)
    add_body(doc, "1. 熟悉本次实验所用的软硬件平台与开发工具链，掌握完整实验搭建、运行与测试流程。", indent=False)
    add_body(doc, "2. 理解核心算法/系统的基本原理与关键模块作用，能够定量推导或计算核心指标。", indent=False)
    add_body(doc, "3. 通过控制变量对比实验，分析关键参数变化对系统收敛速度、稳定性与核心性能指标的影响。", indent=False)
    add_body(doc, "4. 设计并验证针对性的结构或策略改进方案，客观评估性能提升与计算开销之间的权衡。", indent=False)

    # Chapter 2
    add_heading(doc, "2 实验内容", level=1)
    add_subtask_heading(doc, "1. 基准实验搭建与验证")
    add_body(doc, "（1）配置实验环境并完成原始数据的读取、清洗或预处理。")
    add_body(doc, "（2）实现基准方案 A0，记录完整过程指标并输出基准测试结果。")
    add_subtask_heading(doc, "2. 参数敏感性与对比实验")
    add_body(doc, "（1）以 A0 为基准，分别调整关键超参数或工作条件（A1–A4），比较各组收敛速度与最终表现。")
    add_body(doc, "（2）在不同阶段检查点记录中间结果，分析阶段演进趋势。")
    add_subtask_heading(doc, "3. 改进方案设计与深入分析")
    add_body(doc, "（1）在相近资源约束下构建改进方案 B1 与 B2，开展消融对比。")
    add_body(doc, "（2）结合典型错例、误差分布或细分维度指标，定位性能瓶颈并总结改进方向。")

    # Chapter 3
    add_heading(doc, "3 实验原理", level=1)
    add_heading(doc, "3.1 核心机理与数学模型", level=2)
    add_body(
        doc,
        "此处结合本次实验具体对象简明阐述核心原理，避免整段照抄教材。涉及定量关系时，使用居中公式并紧跟符号说明，"
        "同时结合本次实验的实际参数给出具体算例。例如，设输入特征边长为 L、窗口边长为 K、步长为 S、每侧填充 P，则输出边长为",
    )
    add_equation(doc, "L_out = ⌊(L + 2P − K) / S⌋ + 1", eq_num="(1)")
    add_body(
        doc,
        "式中，L_out 表示输出特征尺寸，⌊·⌋ 表示向下取整。在本实验的基准方案 A0 中，第一层采用 K = 5、S = 1 且四周填充 P = 2，因此输出边长保持不变。",
        indent=False,
    )

    add_heading(doc, "3.2 系统或模型结构", level=2)
    add_body(
        doc,
        "结合清晰的结构示意图标注关键模块的数据流向、输入输出维度或接口关系，如图 1 所示。图题置于图片正下方，并在正文中对图内关键信息作对应解读。",
    )
    add_figure_placeholder(
        doc,
        "示例图占位区域（替换为系统架构图 / 原理示意图 / 网络结构图）",
        caption="图 1  基准方案核心结构示意图",
    )

    # Chapter 4
    add_heading(doc, "4 实验环境与实验对象", level=1)
    add_heading(doc, "4.1 实验环境", level=2)
    add_body(
        doc,
        "说明实验运行的硬件平台、操作系统、软件版本与随机种子等可复现条件。表 1 列出本次实验的主要环境配置。",
    )
    add_three_line_table(
        doc,
        headers=["配置项目", "具体配置"],
        rows=[
            ["计算资源", "CPU（8 vCPUs），32 GiB 内存"],
            ["操作系统与环境", "Windows 11 / JupyterLab 4.4"],
            ["编程语言", "Python 3.13"],
            ["核心依赖库", "NumPy / PyTorch / MindSpore（按实际填写）"],
        ],
        caption="表 1  实验环境配置",
        col_widths_cm=[4.5, 10.5],
    )

    add_heading(doc, "4.2 实验对象与数据预处理", level=2)
    add_body(
        doc,
        "介绍测试数据集、输入样本规模、类别分布或实验测试对象的基本特征，并写明训练/测试划分方式、归一化参数、增强策略或噪声过滤步骤，确保各对照组使用完全一致的评估输入。",
    )

    # Chapter 5
    add_heading(doc, "5 实验过程与方案设计", level=1)
    add_heading(doc, "5.1 基准方案构建", level=2)
    add_body(
        doc,
        "表 2 列出基准方案 A0 的各模块配置与关键规模参数，表尾以细线分隔给出合计值。复杂代码无需整篇粘贴，仅保留最核心的实现片段即可。",
    )
    add_three_line_table(
        doc,
        headers=["模块名称", "核心操作", "输出维度", "参数量 / 开销"],
        rows=[
            ["输入层", "标准输入样本", "3×32×32", "0"],
            ["特征提取块 1", "卷积 + 激活 + 池化", "6×16×16", "450"],
            ["特征提取块 2", "卷积 + 激活 + 池化", "16×8×8", "2,400"],
            ["分类输出层", "展平 + 全连接映射", "10", "134,014"],
            ["合计", "—", "—", "136,864"],
        ],
        caption="表 2  基准方案 A0 的模块结构与参数规模",
        col_widths_cm=[3.4, 5.2, 3.2, 3.4],
        has_summary_row=True,
    )
    add_body(doc, "A0 的核心前向计算逻辑如下：")
    add_code_block(
        doc,
        "def forward(self, x):\n"
        "    x = self.pool(self.relu(self.conv1(x)))\n"
        "    x = self.pool(self.relu(self.conv2(x)))\n"
        "    x = self.flatten(x)\n"
        "    return self.classifier(x)\n",
    )

    add_heading(doc, "5.2 实验流程设计", level=2)
    add_body(
        doc,
        "交代初始化方式、迭代策略、中间结果保存点与评估口径，并配合简洁流程图展示端到端执行过程，如图 2 所示。",
    )
    add_figure_placeholder(
        doc,
        "示例图占位区域（替换为实验执行与评估流程图）",
        caption="图 2  实验运行与评估流程",
    )

    add_heading(doc, "5.3 控制变量对比与改进设计", level=2)
    add_body(
        doc,
        "明确列出各组实验的控制变量矩阵（表 3），说明每组实验单独考察的因素，避免多个变量同时变动导致因果不清。",
    )
    add_three_line_table(
        doc,
        headers=["组别", "关键参数 1", "关键参数 2", "结构策略", "对比目的"],
        rows=[
            ["A0", "32", "0.001", "基准结构", "基准组"],
            ["A1", "64", "0.001", "基准结构", "参数 1 对比"],
            ["A2", "32", "0.0001", "基准结构", "参数 2 对比"],
            ["B1", "32", "0.001", "结构改进", "结构有效性验证"],
            ["B2", "32", "0.001", "结构改进 + 策略优化", "消融验证"],
        ],
        caption="表 3  控制变量与改进方案实验矩阵",
        col_widths_cm=[1.8, 2.6, 2.6, 4.2, 4.0],
    )

    # Chapter 6
    add_heading(doc, "6 实验结果与分析", level=1)
    add_heading(doc, "6.1 基准实验结果", level=2)
    add_body(
        doc,
        "先给出基准组的完整过程曲线（如图 3 所示）与分阶段统计表，用精确数值描述收敛趋势、峰值与最终表现，避免使用“效果显著提升”等空泛形容词。",
    )
    add_figure_placeholder(
        doc,
        "示例图占位区域（替换为过程指标曲线 / 对比柱状图 / 波形图）",
        caption="图 3  基准方案与改进方案核心指标变化曲线",
    )

    add_heading(doc, "6.2 关键参数对比分析", level=2)
    add_body(
        doc,
        "逐一分析每个单因素变量（如批次大小、学习率、轮次或硬件参数）对收敛速度、波动幅度、测试性能与运行耗时的影响；如出现异常失效组，应进一步排查日志或中间状态给出机理解释。",
    )

    add_heading(doc, "6.3 改进方案与综合性能对比", level=2)
    add_body(
        doc,
        "汇总全部实验组的准确率/误差、耗时与资源开销（表 4），明确指出收益来源以及性能与时间成本之间的折中关系。",
    )
    add_three_line_table(
        doc,
        headers=["组别", "核心指标 1", "核心指标 2", "总耗时（分）", "相对基准变化"],
        rows=[
            ["A0", "68.92%", "0.9082", "26.09", "基准"],
            ["B1", "78.38%", "0.6454", "75.00", "+9.46 pp"],
            ["B2", "82.68%", "0.5226", "135.72", "+13.76 pp"],
        ],
        caption="表 4  各实验组综合性能与耗时对比",
        col_widths_cm=[2.0, 3.0, 3.0, 3.4, 3.8],
    )

    add_heading(doc, "6.4 典型案例与误差分析", level=2)
    add_body(
        doc,
        "结合具体错例、混淆矩阵或细分维度召回率，分析哪些场景容易出错、改进方案究竟纠正了哪类错误又在哪些方向引入了新误差，避免只看总平均分。",
    )

    # Chapter 7
    add_heading(doc, "7 实验总结与思考", level=1)
    add_heading(doc, "7.1 实验结论", level=2)
    add_body(
        doc,
        "用 2–3 段高度凝练的实测数据结论收束全文：明确回答第 1 章提出的各项实验目的，交代最佳折中方案与关键定量发现。",
    )

    add_heading(doc, "7.2 实验局限", level=2)
    add_body(
        doc,
        "客观指出本次实验设计的边界与不足（例如：仅使用单一随机种子、未独立划分验证集、部分变量耦合未能完全拆解、算力限制导致未测试更大规模配置等）。",
    )

    add_heading(doc, "7.3 改进思路", level=2)
    add_body(
        doc,
        "针对 7.2 节指出的具体局限，提出 2–3 条可执行、可验证的后续实验方案（例如：补充多随机种子均值与标准差统计、设计单变量消融实验、针对主要错例类别补充针对性特征或数据增强）。",
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    print(f"Generated reference template: {output_path}")


def clear_document_body(doc: Document) -> None:
    """Remove all body elements while preserving sectPr (margins, headers, footers) and styles."""
    body = doc._body._body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


def cmd_init(output_path: Path, template_path: Path | None, title: str | None, keep_body: bool) -> None:
    src = template_path if template_path else DEFAULT_TEMPLATE_PATH
    if not src.exists():
        raise FileNotFoundError(f"Template not found: {src}")
    doc = Document(str(src))
    if not keep_body:
        clear_document_body(doc)
        if title:
            add_title(doc, title)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    print(f"Initialized document at {output_path} from {src} (keep_body={keep_body})")


def _paragraph_diag(p) -> str:
    style_name = p.style.name if p.style else "None"
    pf = p.paragraph_format
    flags: list[str] = []
    if pf.line_spacing_rule == WD_LINE_SPACING.EXACTLY:
        flags.append("FIXED_LINE_SPACING")
    return f"{style_name}" + (f" | {','.join(flags)}" if flags else "")


def _analyze_captions_and_refs(
    label: str,
    captions: list[tuple[str, int]],
    refs: list[tuple[str, int]],
) -> list[str]:
    """Audit figure/table numbering continuity, duplicates, phantom refs, and orphan captions."""
    issues: list[str] = []
    if not captions and not refs:
        return issues

    # 1. Duplicate caption numbers
    seen_pos: dict[str, list[int]] = {}
    for num, pidx in captions:
        seen_pos.setdefault(num, []).append(pidx)
    for num, pidxs in seen_pos.items():
        if len(pidxs) > 1:
            locs = ", ".join(f"P{p:03d}" for p in pidxs)
            issues.append(f"- `[编号重号]` {label} {num} 重复出现（位置：{locs}）")

    # 2. Continuity & ordering (plain integer vs chapter-scoped)
    cap_nums = [num for num, _ in captions]
    if cap_nums and all(re.fullmatch(r"\d+", n) for n in cap_nums):
        ints = [int(n) for n in cap_nums]
        for idx in range(1, len(ints)):
            if ints[idx] < ints[idx - 1]:
                issues.append(
                    f"- `[编号倒置]` {label} {cap_nums[idx]}（P{captions[idx][1]:03d}）出现在 {label} {cap_nums[idx - 1]}（P{captions[idx - 1][1]:03d}）之后"
                )
        missing = sorted(set(range(1, max(ints) + 1)) - set(ints))
        if missing:
            miss_str = ", ".join(f"{label} {m}" for m in missing)
            issues.append(f"- `[编号跳号/缺失]` 缺少：{miss_str}")
    elif cap_nums and all(re.fullmatch(r"\d+[-.]\d+", n) for n in cap_nums):
        by_chap: dict[str, list[tuple[int, str, int]]] = {}
        for num, pidx in captions:
            chap, sub = re.split(r"[-.]", num)
            by_chap.setdefault(chap, []).append((int(sub), num, pidx))
        for chap, items in by_chap.items():
            subs = [s for s, _, _ in items]
            for idx in range(1, len(subs)):
                if subs[idx] < subs[idx - 1]:
                    issues.append(
                        f"- `[编号倒置]` 第 {chap} 章内 {label} {items[idx][1]}（P{items[idx][2]:03d}）出现在 {label} {items[idx - 1][1]} 之后"
                    )
            missing = sorted(set(range(1, max(subs) + 1)) - set(subs))
            if missing:
                miss_str = ", ".join(f"{label} {chap}-{m}" for m in missing)
                issues.append(f"- `[编号跳号/缺失]` 第 {chap} 章缺少：{miss_str}")

    # 3. Cross-check body references against actual captions
    cap_set = set(cap_nums)
    ref_first_pos: dict[str, int] = {}
    for num, pidx in refs:
        ref_first_pos.setdefault(num, pidx)
    ref_set = set(ref_first_pos.keys())

    for num in sorted(ref_set - cap_set):
        issues.append(f"- `[幽灵引用]` `[P{ref_first_pos[num]:03d}]` 正文引用了 {label} {num}，但全文未检测到对应{label}题")
    for num, pidx in captions:
        if num not in ref_set:
            issues.append(f"- `[未在正文引用]` `[P{pidx:03d}]` 存在 {label} {num}，但正文未显式引用")

    # 4. Gentle notice for forward cross-section jumps in plain integer numbering
    if cap_nums and all(re.fullmatch(r"\d+", n) for n in cap_nums):
        max_seen_ref = 0
        warned_jump: set[str] = set()
        for num, pidx in refs:
            if num not in cap_set or not re.fullmatch(r"\d+", num):
                continue
            val = int(num)
            if val > max_seen_ref + 1 and num not in warned_jump:
                warned_jump.add(num)
                issues.append(
                    f"- `[跨节引用提示]` `[P{pidx:03d}]` 在引用更小编号前先引用了 {label} {num}，若属跨节引用总图，建议注明章节引导（如“见 X.X 节{label} {num}”）"
                )
            if val > max_seen_ref:
                max_seen_ref = val

    return issues


def cmd_inspect(input_path: Path, out_path: Path | None) -> None:
    if not input_path.exists():
        raise FileNotFoundError(f"File not found: {input_path}")
    doc = Document(str(input_path))

    lines: list[str] = []
    lines.append(f"# DOCX 体检与全文提取报告：{input_path.name}")
    lines.append("")

    # 1. Page setup
    lines.append("## 1. 页面设置与样式概览")
    for idx, sec in enumerate(doc.sections, 1):
        w = sec.page_width.cm if sec.page_width else 0
        h = sec.page_height.cm if sec.page_height else 0
        tm = sec.top_margin.cm if sec.top_margin else 0
        bm = sec.bottom_margin.cm if sec.bottom_margin else 0
        lm = sec.left_margin.cm if sec.left_margin else 0
        rm = sec.right_margin.cm if sec.right_margin else 0
        lines.append(
            f"- Section {idx}: {w:.2f}cm × {h:.2f}cm | 边距 上{tm:.2f} 下{bm:.2f} 左{lm:.2f} 右{rm:.2f} cm"
        )

    img_count = len(doc.inline_shapes)
    lines.append(f"- 段落数：{len(doc.paragraphs)} | 表格数：{len(doc.tables)} | 嵌入式图片数：{img_count}")
    lines.append("")

    # 2. Headings outline
    lines.append("## 2. 标题大纲")
    headings = []
    for i, p in enumerate(doc.paragraphs, 1):
        txt = p.text.strip()
        if not txt:
            continue
        sname = p.style.name if p.style else ""
        if sname.startswith("Heading") or sname == "Title" or re.match(r"^(第[一二三四五六七八九十]+章|[一二三四五六七八九十]+、|\d+(\.\d+){0,2}\s+\S)", txt):
            headings.append((i, sname, txt))
    if headings:
        for i, sname, txt in headings:
            lines.append(f"- `[P{i:03d}]` ({sname}) {txt}")
    else:
        lines.append("- （未检测到明显标题）")
    lines.append("")

    # 3. Mechanical checks
    lines.append("## 3. 自动化机械检查告警")
    warnings: list[str] = []
    fig_caps: list[tuple[str, int]] = []
    tbl_caps: list[tuple[str, int]] = []
    fig_refs: list[tuple[str, int]] = []
    tbl_refs: list[tuple[str, int]] = []
    all_scan_patterns = AI_PATTERNS + SENSITIVE_PATTERNS

    for i, p in enumerate(doc.paragraphs, 1):
        txt = p.text.strip()
        if not txt:
            continue
        if p.paragraph_format.line_spacing_rule == WD_LINE_SPACING.EXACTLY:
            warnings.append(f"- `[P{i:03d}]` [排版] 使用了固定值行距，若含行内公式/上下标可能被截断：`{txt[:40]}`")
        for category, pattern in all_scan_patterns:
            for m in re.finditer(pattern, txt):
                warnings.append(f"- `[P{i:03d}]` [{category}] 命中 `{m.group(0)}` -> “{txt[:60]}”")

        is_caption_like = (p.style and "caption" in p.style.name.lower()) or (
            len(txt) <= 45 and not txt.endswith(("。", ".", "：", ":"))
        )
        matched_caption = False
        if is_caption_like:
            m_fig = re.match(r"^图\s*([0-9]+(?:[-.][0-9]+)?)\b", txt)
            if m_fig:
                fig_caps.append((m_fig.group(1), i))
                matched_caption = True
            m_tbl = re.match(r"^表\s*([0-9]+(?:[-.][0-9]+)?)\b", txt)
            if m_tbl:
                tbl_caps.append((m_tbl.group(1), i))
                matched_caption = True

        # Extract in-text figure/table references (skip captions and TOC lines with tabs)
        if not matched_caption and "\t" not in txt:
            for m in re.finditer(r"图\s*([0-9]+(?:[-.][0-9]+)?)\b", txt):
                fig_refs.append((m.group(1), i))
            for m in re.finditer(r"表\s*([0-9]+(?:[-.][0-9]+)?)\b", txt):
                tbl_refs.append((m.group(1), i))

    for t_idx, tbl in enumerate(doc.tables, 1):
        for r_idx, row in enumerate(tbl.rows, 1):
            for c_idx, cell in enumerate(row.cells, 1):
                ctxt = cell.text.strip()
                if not ctxt:
                    continue
                for category, pattern in all_scan_patterns:
                    for m in re.finditer(pattern, ctxt):
                        preview = ctxt.replace("\n", " ")[:50]
                        warnings.append(
                            f"- `[T{t_idx:02d} R{r_idx}C{c_idx}]` [{category}] 命中 `{m.group(0)}` -> “{preview}”"
                        )

    warnings.extend(_analyze_captions_and_refs("图", fig_caps, fig_refs))
    warnings.extend(_analyze_captions_and_refs("表", tbl_caps, tbl_refs))

    if warnings:
        lines.extend(warnings)
    else:
        lines.append("- 未命中自动化规则告警（仍需人工/语义审校）。")
    fig_summary = ", ".join(f"{n}@P{p:03d}" for n, p in fig_caps)
    tbl_summary = ", ".join(f"{n}@P{p:03d}" for n, p in tbl_caps)
    lines.append(f"- 检测到的图题编号：{fig_summary if fig_summary else '无'}")
    lines.append(f"- 检测到的表题编号：{tbl_summary if tbl_summary else '无'}")
    lines.append("")

    # 4. Numbered full text
    lines.append("## 4. 正文分段提取（带段落编号）")
    for i, p in enumerate(doc.paragraphs, 1):
        txt = p.text.strip()
        if not txt:
            continue
        lines.append(f"- `[P{i:03d}]` [{_paragraph_diag(p)}] {txt}")
    lines.append("")

    # 5. Tables dump
    lines.append("## 5. 表格内容提取")
    if not doc.tables:
        lines.append("- （无表格）")
    for t_idx, tbl in enumerate(doc.tables, 1):
        lines.append(f"### `[T{t_idx:02d}]` ({len(tbl.rows)} 行 × {len(tbl.columns)} 列)")
        for r_idx, row in enumerate(tbl.rows, 1):
            vals = [cell.text.strip().replace("\n", " / ") for cell in row.cells]
            lines.append(f"  - R{r_idx}: " + " | ".join(vals))
        lines.append("")

    report = "\n".join(lines)
    if out_path:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(report, encoding="utf-8")
        print(f"Wrote inspection report to: {out_path}")
    else:
        print(report)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Word (.docx) helper for lab-report skill.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_build = sub.add_parser("build-template", help="Generate default reference-template.docx")
    p_build.add_argument("output", nargs="?", default=str(DEFAULT_TEMPLATE_PATH))

    p_init = sub.add_parser("init", help="Initialize a new .docx from a template")
    p_init.add_argument("output")
    p_init.add_argument("--template", default=None, help="Course template .docx (default: reference-template.docx)")
    p_init.add_argument("--title", default=None, help="Optional report title to insert")
    p_init.add_argument("--keep-body", action="store_true", help="Keep template body (useful for course templates)")

    p_insp = sub.add_parser("inspect", help="Inspect .docx structure, typography, AI-isms, and dump text")
    p_insp.add_argument("input")
    p_insp.add_argument("--out", default=None, help="Optional markdown output file path")

    args = parser.parse_args(argv)
    if args.cmd == "build-template":
        cmd_build_template(Path(args.output))
    elif args.cmd == "init":
        cmd_init(
            Path(args.output),
            Path(args.template) if args.template else None,
            args.title,
            args.keep_body,
        )
    elif args.cmd == "inspect":
        cmd_inspect(Path(args.input), Path(args.out) if args.out else None)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
