"""Global Word styles, A4 margin normalization, and native section break engine."""

from __future__ import annotations

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from .profiler import DocumentProfile


def _set_run_font_times(style_or_run, size_pt: float, bold: bool = False, italic: bool = False) -> None:
    font = style_or_run.font
    font.name = "Times New Roman"
    font.size = Pt(size_pt)
    font.bold = bold
    font.italic = italic
    font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    rpr = style_or_run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), "Times New Roman")


def _ensure_style(doc: Document, name: str, base_name: str = "Normal"):
    styles = doc.styles
    if name in styles:
        return styles[name]
    st = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    if base_name in styles:
        st.base_style = styles[base_name]
    return st


def configure_global_styles(doc: Document, profile: DocumentProfile | None = None) -> None:
    """Configure consistent global Times New Roman styles across the entire document."""
    body_spacing = profile.rules.body_line_spacing if profile else 1.5
    bib_intra = profile.rules.bib_intra_spacing if profile else 1.0

    normal = doc.styles["Normal"]
    _set_run_font_times(normal, 12.0, bold=False)
    normal.paragraph_format.line_spacing = body_spacing
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)

    cover_title = _ensure_style(doc, "CoverTitle")
    _set_run_font_times(cover_title, 14.0, bold=True)
    cover_title.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cover_title.paragraph_format.line_spacing = 1.0
    cover_title.paragraph_format.space_before = Pt(0)
    cover_title.paragraph_format.space_after = Pt(0)

    cover_id = _ensure_style(doc, "CoverIdentity")
    _set_run_font_times(cover_id, 14.0, bold=True)
    cover_id.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cover_id.paragraph_format.line_spacing = 1.5
    cover_id.paragraph_format.space_before = Pt(0)
    cover_id.paragraph_format.space_after = Pt(0)

    ch_heading = _ensure_style(doc, "ChapterHeading", base_name="Heading 1")
    _set_run_font_times(ch_heading, 14.0, bold=True)
    ch_heading.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ch_heading.paragraph_format.line_spacing = 1.0
    ch_heading.paragraph_format.space_before = Pt(0)
    ch_heading.paragraph_format.space_after = Pt(24)  # 3-spasi gap below chapter title
    ch_heading.paragraph_format.keep_with_next = True

    sub_heading = _ensure_style(doc, "SubHeading", base_name="Heading 2")
    _set_run_font_times(sub_heading, 12.0, bold=True)
    sub_heading.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_heading.paragraph_format.line_spacing = 1.15
    sub_heading.paragraph_format.space_before = Pt(18)
    sub_heading.paragraph_format.space_after = Pt(12)
    sub_heading.paragraph_format.keep_with_next = True

    sub_sub = _ensure_style(doc, "SubSubHeading", base_name="Heading 3")
    _set_run_font_times(sub_sub, 12.0, bold=True)
    sub_sub.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    sub_sub.paragraph_format.line_spacing = 1.15
    sub_sub.paragraph_format.space_before = Pt(12)
    sub_sub.paragraph_format.space_after = Pt(6)
    sub_sub.paragraph_format.keep_with_next = True

    body_indent = _ensure_style(doc, "BodyIndent")
    _set_run_font_times(body_indent, 12.0, bold=False)
    body_indent.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    body_indent.paragraph_format.line_spacing = body_spacing
    body_indent.paragraph_format.first_line_indent = Cm(1.0)
    body_indent.paragraph_format.space_before = Pt(0)
    body_indent.paragraph_format.space_after = Pt(6)

    body_plain = _ensure_style(doc, "BodyPlain")
    _set_run_font_times(body_plain, 12.0, bold=False)
    body_plain.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    body_plain.paragraph_format.line_spacing = body_spacing
    body_plain.paragraph_format.first_line_indent = Cm(0.0)
    body_plain.paragraph_format.space_before = Pt(0)
    body_plain.paragraph_format.space_after = Pt(6)

    body_list = _ensure_style(doc, "BodyList")
    _set_run_font_times(body_list, 12.0, bold=False)
    body_list.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    body_list.paragraph_format.line_spacing = body_spacing
    body_list.paragraph_format.left_indent = Cm(1.2)
    body_list.paragraph_format.first_line_indent = Cm(-0.6)
    body_list.paragraph_format.space_before = Pt(0)
    body_list.paragraph_format.space_after = Pt(3)

    tbl_caption = _ensure_style(doc, "TableCaption")
    _set_run_font_times(tbl_caption, 12.0, bold=False)
    tbl_caption.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    tbl_caption.paragraph_format.line_spacing = 1.0
    tbl_caption.paragraph_format.space_before = Pt(12)
    tbl_caption.paragraph_format.space_after = Pt(4)
    tbl_caption.paragraph_format.keep_with_next = True

    bib = _ensure_style(doc, "Bibliography")
    _set_run_font_times(bib, 12.0, bold=False)
    bib.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    bib.paragraph_format.line_spacing = bib_intra
    bib.paragraph_format.left_indent = Cm(1.25)
    bib.paragraph_format.first_line_indent = Cm(-1.25)
    bib.paragraph_format.space_before = Pt(0)
    bib.paragraph_format.space_after = Pt(9)


def apply_a4_margins(section, margins_cm: tuple[float, float, float, float] = (4.0, 3.0, 3.0, 3.0)) -> None:
    """Normalize a section to A4 (21.0 x 29.7 cm) with (left, top, right, bottom) margins."""
    left, top, right, bottom = margins_cm
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(left)
    section.top_margin = Cm(top)
    section.right_margin = Cm(right)
    section.bottom_margin = Cm(bottom)
    section.header_distance = Cm(1.5)
    section.footer_distance = Cm(1.5)


def set_section_page_number_format(section, fmt: str = "decimal", start: int | None = 1) -> None:
    """Set OOXML <w:pgNumType w:fmt=... w:start=.../> on the section."""
    sect_pr = section._sectPr
    existing = sect_pr.find(qn("w:pgNumType"))
    if existing is not None:
        sect_pr.remove(existing)
    attrs = f'w:fmt="{fmt}"'
    if start is not None:
        attrs += f' w:start="{start}"'
    pg_num = parse_xml(f"<w:pgNumType {nsdecls('w')} {attrs}/>")
    sect_pr.append(pg_num)


def add_page_number_field(paragraph, alignment: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.CENTER) -> None:
    """Insert a genuine native Word PAGE field into header or footer paragraph."""
    paragraph.alignment = alignment
    run = paragraph.add_run()
    _set_run_font_times(run, 12.0, bold=False)

    fld_begin = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instr = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fld_sep = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fld_end = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))

    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(fld_end)


def configure_unnumbered_section(section, margins_cm: tuple[float, float, float, float] = (4.0, 3.0, 3.0, 3.0)) -> None:
    apply_a4_margins(section, margins_cm)
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    for p in section.header.paragraphs:
        p.text = ""
    for p in section.footer.paragraphs:
        p.text = ""


def add_new_page_section(
    doc: Document,
    margins_cm: tuple[float, float, float, float] = (4.0, 3.0, 3.0, 3.0),
    page_num_fmt: str = "decimal",
    start: int = 1,
    position: str = "footer_center",
):
    """Create a WD_SECTION.NEW_PAGE with independent header/footer and native page numbering."""
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    apply_a4_margins(sec, margins_cm)
    sec.header.is_linked_to_previous = False
    sec.footer.is_linked_to_previous = False
    for p in sec.header.paragraphs:
        p.text = ""
    for p in sec.footer.paragraphs:
        p.text = ""

    set_section_page_number_format(sec, fmt=page_num_fmt, start=start)
    if position == "footer_center":
        p = sec.footer.paragraphs[0]
        add_page_number_field(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    elif position == "header_right":
        p = sec.header.paragraphs[0]
        add_page_number_field(p, alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    return sec


def add_continuous_column_section(doc: Document, num_cols: int = 2, space_cm: float = 1.0):
    """Create a WD_SECTION.CONTINUOUS multi-column section (no floating text boxes)."""
    sec = doc.add_section(WD_SECTION.CONTINUOUS)
    sect_pr = sec._sectPr
    cols = sect_pr.find(qn("w:cols"))
    if cols is not None:
        sect_pr.remove(cols)
    space_twips = int(space_cm * 567)
    cols_xml = parse_xml(f'<w:cols {nsdecls("w")} w:num="{num_cols}" w:space="{space_twips}"/>')
    sect_pr.append(cols_xml)
    return sec
