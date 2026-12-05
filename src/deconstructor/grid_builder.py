"""Native Word grids, inline images, dot-leader TOC/LOT entries, and 14 FISTAN tables."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

FISTAN_TABLE_SCHEMAS: dict[int, dict[str, Any]] = {
    1: {
        "headers": ["No", "Lokasi / Jenis Tanah", "Warna Tanah", "Tekstur Lapang", "Struktur", "Konsistensi", "Kedalaman Efektif (cm)"],
        "sample_rows": [
            ["1", "Cindai Alus (Mineral Kasar)", "[Warna]", "[Tekstur]", "[Struktur]", "[Konsistensi]", "[Kedalaman]"],
            ["2", "Lahan Faperta (Mineral Sedang)", "[Warna]", "[Tekstur]", "[Struktur]", "[Konsistensi]", "[Kedalaman]"],
        ],
    },
    2: {
        "headers": ["No", "Lokasi Tanah Gambut", "Kedalaman (cm)", "Tingkat Dekomposisi", "Warna Air Perasan", "Keterangan"],
        "sample_rows": [
            ["1", "Sukamara / Gambut", "0 - 30", "[Fibrik/Hemik/Saprik]", "[Warna]", "[Catatan]"],
        ],
    },
    3: {
        "headers": ["No", "Lokasi / Kedalaman", "Skala Von Post (H1-H10)", "Warna Cairan Perasan", "Sisa Serat Tumbuhan", "Kelas Kematangan"],
        "sample_rows": [
            ["1", "Gambut (0 - 30 cm)", "[H1-H10]", "[Jernih/Keruh]", "[Persentase]", "[Fibrik/Hemik/Saprik]"],
        ],
    },
    4: {
        "headers": ["No", "Jenis Tanah", "Massa Labu+Air (g)", "Massa Tanah Kering (g)", "Massa Labu+Tanah+Air (g)", "Particle Density (g/cm3)"],
        "sample_rows": [
            ["1", "Mineral Bertekstur Kasar", "[m1]", "[ms]", "[m2]", "[PD]"],
            ["2", "Mineral Bertekstur Sedang", "[m1]", "[ms]", "[m2]", "[PD]"],
            ["3", "Tanah Gambut", "[m1]", "[ms]", "[m2]", "[PD]"],
        ],
    },
    5: {
        "headers": ["No", "Jenis Tanah", "Volume Ring (cm3)", "Massa Ring (g)", "Massa Tanah Kering Oven (g)", "Bulk Density (g/cm3)"],
        "sample_rows": [
            ["1", "Mineral Bertekstur Kasar", "[V]", "[mr]", "[mt]", "[BD]"],
            ["2", "Mineral Bertekstur Sedang", "[V]", "[mr]", "[mt]", "[BD]"],
            ["3", "Tanah Gambut", "[V]", "[mr]", "[mt]", "[BD]"],
        ],
    },
    6: {
        "headers": ["No", "Jenis Tanah", "Bulk Density (g/cm3)", "Particle Density (g/cm3)", "Porositas Total (%)", "Kategori"],
        "sample_rows": [
            ["1", "Mineral Bertekstur Kasar", "[BD]", "[PD]", "[Porositas]", "[Kategori]"],
            ["2", "Mineral Bertekstur Sedang", "[BD]", "[PD]", "[Porositas]", "[Kategori]"],
            ["3", "Tanah Gambut", "[BD]", "[PD]", "[Porositas]", "[Kategori]"],
        ],
    },
    7: {
        "headers": ["No", "Jenis Tanah", "Kadar Air Lapangan (%)", "Kadar Air Kapasitas Lapang (%)", "Selisih (%)", "Keterangan"],
        "sample_rows": [
            ["1", "Mineral Bertekstur Kasar", "[KA Lapang]", "[KA Kap. Lapang]", "[Selisih]", "[Keterangan]"],
            ["2", "Mineral Bertekstur Sedang", "[KA Lapang]", "[KA Kap. Lapang]", "[Selisih]", "[Keterangan]"],
            ["3", "Tanah Gambut", "[KA Lapang]", "[KA Kap. Lapang]", "[Selisih]", "[Keterangan]"],
        ],
    },
    8: {
        "headers": ["No", "Jenis Tanah", "Pasir (%)", "Debu (%)", "Liat (%)", "Kelas Tekstur (USDA)"],
        "sample_rows": [
            ["1", "Mineral Bertekstur Kasar", "[% Pasir]", "[% Debu]", "[% Liat]", "[Kelas]"],
            ["2", "Mineral Bertekstur Sedang", "[% Pasir]", "[% Debu]", "[% Liat]", "[Kelas]"],
        ],
    },
    9: {
        "headers": ["No", "Jenis Tanah", "Volume Perkolasi Q (cm3)", "Tinggi Kolom L (cm)", "Tinggi Muka Air h (cm)", "Waktu t (jam)", "Ks (cm/jam)"],
        "sample_rows": [
            ["1", "Mineral Bertekstur Kasar", "[Q]", "[L]", "[h]", "[t]", "[Ks]"],
            ["2", "Mineral Bertekstur Sedang", "[Q]", "[L]", "[h]", "[t]", "[Ks]"],
        ],
    },
    10: {
        "headers": ["No", "Jenis Tanah", "Hantaran Hidrolik Rata-rata (cm/jam)", "Kelas Permeabilitas", "Implikasi Drainase"],
        "sample_rows": [
            ["1", "Mineral Bertekstur Kasar", "[Ks]", "[Kelas]", "[Implikasi]"],
            ["2", "Mineral Bertekstur Sedang", "[Ks]", "[Kelas]", "[Implikasi]"],
            ["3", "Tanah Gambut", "[Ks]", "[Kelas]", "[Implikasi]"],
        ],
    },
    11: {
        "headers": ["No", "Jenis Tanah", "DMR Agregat Kering (mm)", "DMR Agregat Basah (mm)", "Indeks Kemantapan Agregat", "Kelas Kemantapan"],
        "sample_rows": [
            ["1", "Mineral Bertekstur Kasar", "[DMR Kering]", "[DMR Basah]", "[Indeks]", "[Kelas]"],
            ["2", "Mineral Bertekstur Sedang", "[DMR Kering]", "[DMR Basah]", "[Indeks]", "[Kelas]"],
        ],
    },
    12: {
        "headers": ["No", "Jenis Tanah", "Uji Slaking (Skor)", "Uji Dispersi (Skor)", "Kelas Emerson (1-8)", "Stabilitas Agregat"],
        "sample_rows": [
            ["1", "Mineral Bertekstur Kasar", "[Slaking]", "[Dispersi]", "[Kelas]", "[Stabilitas]"],
            ["2", "Mineral Bertekstur Sedang", "[Slaking]", "[Dispersi]", "[Kelas]", "[Stabilitas]"],
        ],
    },
    13: {
        "headers": ["No", "Sampel Tanah Organik", "Kadar Abu (%)", "Bahan Organik (%)", "Indeks Dekomposisi", "Tingkat Kematangan"],
        "sample_rows": [
            ["1", "Tanah Gambut", "[% Abu]", "[% BO]", "[Indeks]", "[Fibrik/Hemik/Saprik]"],
        ],
    },
    14: {
        "headers": ["No", "Sampel Tanah Organik", "Massa Awal (g)", "Massa Serat Tertahan (g)", "Kadar Serat (%)", "Klasifikasi Gambut"],
        "sample_rows": [
            ["1", "Tanah Gambut", "[m awal]", "[m serat]", "[% Serat]", "[Fibrik/Hemik/Saprik]"],
        ],
    },
}


def _style_run(run, size_pt: float = 12.0, bold: bool = False, italic: bool = False) -> None:
    run.font.name = "Times New Roman"
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), "Times New Roman")


def add_inline_logo(doc: Document, logo_path: Path, width_cm: float = 4.0, height_cm: float = 4.0) -> None:
    """Insert an inline image (<wp:inline>) centered on the cover page."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(18)
    run = p.add_run()
    run.add_picture(str(logo_path), width=Cm(width_cm), height=Cm(height_cm))


def add_runs_with_italics(paragraph, text: str, italic_terms: list[str] | None = None, size_pt: float = 12.0, bold: bool = False) -> None:
    """Append runs to paragraph, italicizing specified foreign/scientific terms cleanly."""
    if not italic_terms:
        r = paragraph.add_run(text)
        _style_run(r, size_pt=size_pt, bold=bold, italic=False)
        return

    escaped = [re.escape(t) for t in sorted(italic_terms, key=len, reverse=True) if t]
    if not escaped:
        r = paragraph.add_run(text)
        _style_run(r, size_pt=size_pt, bold=bold, italic=False)
        return

    pattern = re.compile(r"(" + "|".join(escaped) + r")", re.IGNORECASE)
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos : m.start()])
            _style_run(r, size_pt=size_pt, bold=bold, italic=False)
        r_it = paragraph.add_run(m.group(0))
        _style_run(r_it, size_pt=size_pt, bold=bold, italic=True)
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        _style_run(r, size_pt=size_pt, bold=bold, italic=False)


def add_dot_leader_entry(
    doc: Document,
    label: str,
    page_ref: str = "",
    indent_cm: float = 0.0,
    hanging_cm: float = 0.0,
    space_after_pt: float = 6.0,
    line_spacing: float = 1.0,
    bold: bool = False,
    italic_terms: list[str] | None = None,
    right_tab_cm: float = 14.0,
) -> None:
    """Add a TOC / Daftar Tabel line with native Word dot-leader tab stop."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.left_indent = Cm(indent_cm)
    if hanging_cm:
        pf.first_line_indent = Cm(-hanging_cm)
    pf.line_spacing = line_spacing
    pf.space_before = Pt(0)
    pf.space_after = Pt(space_after_pt)
    pf.tab_stops.add_tab_stop(Cm(right_tab_cm), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

    add_runs_with_italics(p, label, italic_terms=italic_terms, size_pt=12.0, bold=bold)
    if page_ref:
        r_tab = p.add_run(f"\t{page_ref}")
        _style_run(r_tab, size_pt=12.0, bold=bold, italic=False)


def _remove_table_borders(table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is not None:
        tbl_pr.remove(borders)
    no_borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
    )
    tbl_pr.append(no_borders)


def _apply_grid_borders(table, color: str = "333333", sz: str = "4") -> None:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is not None:
        tbl_pr.remove(borders)
    grid = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        "</w:tblBorders>"
    )
    tbl_pr.append(grid)


def _set_cell_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tc_pr.append(shd)


def _set_cell_margins(cell, top_dxa: int = 80, bottom_dxa: int = 80, left_dxa: int = 110, right_dxa: int = 110) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    mar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top_dxa}" w:type="dxa"/>'
        f'<w:left w:w="{left_dxa}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom_dxa}" w:type="dxa"/>'
        f'<w:right w:w="{right_dxa}" w:type="dxa"/>'
        "</w:tcMar>"
    )
    tc_pr.append(mar)


def add_borderless_kv_table(doc: Document, rows: list[tuple[str, str]], col_widths_cm: tuple[float, float, float] = (3.8, 0.5, 9.7)) -> None:
    """Native borderless key-value table (e.g. Lembar Pengesahan Judul/Nama/NIM/Prodi)."""
    table = doc.add_table(rows=len(rows), cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _remove_table_borders(table)

    for idx, (label, value) in enumerate(rows):
        row = table.rows[idx]
        tr_pr = row._tr.get_or_add_trPr()
        tr_pr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        cells_data = [label, ":", value]
        for c_idx, txt in enumerate(cells_data):
            cell = row.cells[c_idx]
            cell.width = Cm(col_widths_cm[c_idx])
            _set_cell_margins(cell, top_dxa=35, bottom_dxa=35, left_dxa=40, right_dxa=40)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(txt)
            _style_run(r, size_pt=12.0, bold=False)


def add_signature_grid(
    doc: Document,
    left_role: str,
    left_name: str,
    left_nim: str,
    right_role: str,
    right_name: str,
    right_nim: str,
    coord_role: str,
    coord_name: str,
    coord_nim: str,
) -> None:
    """Native borderless 2-column signature grid + coordinator block."""
    p_know = doc.add_paragraph()
    p_know.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_know.paragraph_format.space_before = Pt(24)
    p_know.paragraph_format.space_after = Pt(10)
    r_k = p_know.add_run("Mengetahui :")
    _style_run(r_k, size_pt=12.0, bold=False)

    tbl = doc.add_table(rows=2, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _remove_table_borders(tbl)

    col_w = Cm(7.0)
    for row in tbl.rows:
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for c in row.cells:
            c.width = col_w

    # Row 0: Roles
    for idx, role_txt in enumerate((left_role, right_role)):
        p = tbl.rows[0].cells[idx].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(42)
        p.paragraph_format.line_spacing = 1.15
        r = p.add_run(role_txt)
        _style_run(r, size_pt=12.0, bold=False)

    # Row 1: Underlined Name + NIM
    for idx, (nm, nim) in enumerate(((left_name, left_nim), (right_name, right_nim))):
        cell = tbl.rows[1].cells[idx]
        p_name = cell.paragraphs[0]
        p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_name.paragraph_format.space_after = Pt(0)
        p_name.paragraph_format.line_spacing = 1.0
        rn = p_name.add_run(nm)
        _style_run(rn, size_pt=12.0, bold=True)
        rn.font.underline = True

        p_nim = cell.add_paragraph()
        p_nim.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_nim.paragraph_format.space_after = Pt(12)
        p_nim.paragraph_format.line_spacing = 1.0
        rnim = p_nim.add_run(nim)
        _style_run(rnim, size_pt=12.0, bold=True)

    # Coordinator block below
    p_coord_role = doc.add_paragraph()
    p_coord_role.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_coord_role.paragraph_format.space_before = Pt(16)
    p_coord_role.paragraph_format.space_after = Pt(42)
    p_coord_role.paragraph_format.line_spacing = 1.15
    rc = p_coord_role.add_run(coord_role)
    _style_run(rc, size_pt=12.0, bold=False)

    p_cn = doc.add_paragraph()
    p_cn.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cn.paragraph_format.space_after = Pt(0)
    p_cn.paragraph_format.line_spacing = 1.0
    rcn = p_cn.add_run(coord_name)
    _style_run(rcn, size_pt=12.0, bold=True)
    rcn.font.underline = True

    p_cnim = doc.add_paragraph()
    p_cnim.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cnim.paragraph_format.space_after = Pt(0)
    p_cnim.paragraph_format.line_spacing = 1.0
    rcnim = p_cnim.add_run(coord_nim)
    _style_run(rcnim, size_pt=12.0, bold=True)


def add_native_data_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    total_width_cm: float = 14.0,
    jinja_loop_var: str | None = None,
) -> None:
    """Build a crisp native Word table with repeating header, optional docxtpl {%tr for %} loop."""
    ncols = len(headers)
    if ncols == 0:
        return

    # Compute balanced column widths: narrow "No" column if present
    if headers[0].strip().lower() == "no" and ncols > 1:
        no_w = 1.0
        other_w = round((total_width_cm - no_w) / (ncols - 1), 2)
        col_widths = [no_w] + [other_w] * (ncols - 1)
    else:
        w = round(total_width_cm / ncols, 2)
        col_widths = [w] * ncols

    if jinja_loop_var:
        # 4 rows: header, {%tr for row in var %}, data row with {{ row[i] }}, {%tr endfor %}
        table = doc.add_table(rows=4, cols=ncols)
    else:
        table = doc.add_table(rows=1 + max(len(rows), 1), cols=ncols)

    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _apply_grid_borders(table)

    # Header row
    hdr_row = table.rows[0]
    hdr_tr_pr = hdr_row._tr.get_or_add_trPr()
    hdr_tr_pr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    hdr_tr_pr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for c_idx, h_text in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        cell.width = Cm(col_widths[c_idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(cell, "EEF1F4")
        _set_cell_margins(cell, top_dxa=70, bottom_dxa=70, left_dxa=80, right_dxa=80)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_text)
        _style_run(r, size_pt=10.5, bold=True)

    if jinja_loop_var:
        # docxtpl row loop syntax: {%tr for row in ... %}
        table.rows[1].cells[0].paragraphs[0].text = f"{{%tr for row in {jinja_loop_var} %}}"
        data_row = table.rows[2]
        data_row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for c_idx in range(ncols):
            cell = data_row.cells[c_idx]
            cell.width = Cm(col_widths[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_margins(cell, top_dxa=65, bottom_dxa=65, left_dxa=80, right_dxa=80)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx == 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(f"{{{{ row[{c_idx}] }}}}")
            _style_run(r, size_pt=10.5, bold=False)
        table.rows[3].cells[0].paragraphs[0].text = "{%tr endfor %}"
    else:
        render_rows = rows if rows else [[""] * ncols]
        for r_idx, row_vals in enumerate(render_rows):
            row = table.rows[1 + r_idx]
            row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
            for c_idx in range(ncols):
                val = row_vals[c_idx] if c_idx < len(row_vals) else ""
                cell = row.cells[c_idx]
                cell.width = Cm(col_widths[c_idx])
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                _set_cell_margins(cell, top_dxa=65, bottom_dxa=65, left_dxa=80, right_dxa=80)
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx == 0 else WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(str(val))
                _style_run(r, size_pt=10.5, bold=False)

    # Small spacer after table
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sp.paragraph_format.line_spacing = 1.0
