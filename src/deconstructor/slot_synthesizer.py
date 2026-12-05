"""Dual-mode template synthesizer (*_HUMAN.docx & *_JINJA.docx) + pure OOXML verifier."""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from .grid_builder import (
    FISTAN_TABLE_SCHEMAS,
    add_borderless_kv_table,
    add_dot_leader_entry,
    add_inline_logo,
    add_native_data_table,
    add_runs_with_italics,
    add_signature_grid,
)
from .profiler import DocumentProfile, TableSpec, profile_pdf, save_profile_json
from .section_engine import (
    add_new_page_section,
    configure_global_styles,
    configure_unnumbered_section,
)

TWIPS_TO_CM = 2.54 / 1440.0

FORBIDDEN_CALLOUT_STRINGS = [
    "jarak 3 cm",
    "jarak 4 cm",
    "spasi 1,0",
    "spasi 1,5",
    "spasi 3,0",
    "lambang ulm terbaru",
    "jenis tulisan times new roman",
    "catatan tambahan",
]


@dataclass
class SectionAudit:
    index: int
    width_cm: float
    height_cm: float
    margin_left_cm: float
    margin_top_cm: float
    margin_right_cm: float
    margin_bottom_cm: float
    page_num_fmt: str
    is_a4_4333: bool


@dataclass
class VerificationReport:
    docx_path: str
    txbx_count: int
    anchor_count: int
    vml_shape_count: int
    frame_pr_count: int
    inline_image_count: int
    native_table_count: int
    leaked_callouts: list[str] = field(default_factory=list)
    unrendered_jinja_tags: list[str] = field(default_factory=list)
    sections_audit: list[SectionAudit] = field(default_factory=list)
    passed: bool = False

    def to_dict(self) -> dict:
        return asdict(self)


@dataclass
class DeconstructResult:
    profile: DocumentProfile
    human_docx_path: str
    jinja_docx_path: str
    profile_json_path: str
    human_verification: VerificationReport
    jinja_verification: VerificationReport


def _add_styled_p(doc: Document, text: str, style: str, alignment: WD_ALIGN_PARAGRAPH | None = None, space_after: float | None = None) -> None:
    p = doc.add_paragraph(style=style)
    if alignment is not None:
        p.alignment = alignment
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)
    if text:
        p.add_run(text)


def _add_cover_and_pengesahan(doc: Document, profile: DocumentProfile, mode: str) -> None:
    """Section 1 (unnumbered): Cover page + Page Break + Lembar Pengesahan."""
    margins = (
        profile.rules.margin_left_cm,
        profile.rules.margin_top_cm,
        profile.rules.margin_right_cm,
        profile.rules.margin_bottom_cm,
    )
    configure_unnumbered_section(doc.sections[0], margins_cm=margins)

    if mode == "jinja":
        _add_styled_p(doc, "{{ judul_cover }}", "CoverTitle")
    else:
        for line in profile.cover_title_lines:
            _add_styled_p(doc, line, "CoverTitle")

    if profile.logo and Path(profile.logo.path).exists():
        add_inline_logo(
            doc,
            Path(profile.logo.path),
            width_cm=profile.rules.cover_logo_width_cm,
            height_cm=profile.rules.cover_logo_height_cm,
        )

    _add_styled_p(doc, "Oleh :", "CoverIdentity", space_after=6)
    if mode == "jinja":
        _add_styled_p(doc, "{{ nama_kapital }}", "CoverIdentity", space_after=6)
        _add_styled_p(doc, "{{ nim }}", "CoverIdentity", space_after=6)
        _add_styled_p(doc, "{{ kelompok_kapital }}", "CoverIdentity", space_after=36)
    else:
        _add_styled_p(doc, "[NAMA MAHASISWA KAPITAL]", "CoverIdentity", space_after=6)
        _add_styled_p(doc, "[NIM MAHASISWA]", "CoverIdentity", space_after=6)
        _add_styled_p(doc, "[KELOMPOK KAPITAL]", "CoverIdentity", space_after=36)

    for inst_line in profile.cover_institution_lines:
        _add_styled_p(doc, inst_line, "CoverTitle")
    _add_styled_p(doc, "{{ tahun }}" if mode == "jinja" else "[TAHUN]", "CoverTitle")

    doc.add_page_break()

    # Lembar Pengesahan
    _add_styled_p(doc, "LEMBAR PENGESAHAN", "ChapterHeading")
    _add_styled_p(doc, profile.pengesahan_statement, "BodyIndent")

    if mode == "jinja":
        kv_rows = [
            ("Judul", "{{ judul_laporan }}"),
            ("Nama", "{{ nama }}"),
            ("NIM", "{{ nim }}"),
            ("Program Studi", "{{ program_studi }}"),
        ]
        add_borderless_kv_table(doc, kv_rows)
        add_signature_grid(
            doc,
            left_role="Asisten Praktikum {{ kelompok }}",
            left_name="{{ asisten_nama }}",
            left_nim="{{ asisten_nim }}",
            right_role="Nama Praktikan {{ kelompok }}",
            right_name="{{ nama }}",
            right_nim="{{ nim }}",
            coord_role="Koordinator Asisten Praktikum",
            coord_name="{{ koordinator_nama }}",
            coord_nim="{{ koordinator_nim }}",
        )
    else:
        kv_rows = [
            ("Judul", "[JUDUL LAPORAN]"),
            ("Nama", "[NAMA MAHASISWA]"),
            ("NIM", "[NIM]"),
            ("Program Studi", "[PROGRAM STUDI]"),
        ]
        add_borderless_kv_table(doc, kv_rows)
        add_signature_grid(
            doc,
            left_role="Asisten Praktikum [KELOMPOK]",
            left_name="[NAMA ASISTEN]",
            left_nim="[NIM ASISTEN]",
            right_role="Nama Praktikan [KELOMPOK]",
            right_name="[NAMA PRAKTIKAN]",
            right_nim="[NIM PRAKTIKAN]",
            coord_role="Koordinator Asisten Praktikum",
            coord_name="[NAMA KOORDINATOR]",
            coord_nim="[NIM KOORDINATOR]",
        )


def _add_front_matter_roman(doc: Document, profile: DocumentProfile) -> None:
    """Section 2 (Roman i, ii...): DAFTAR ISI & DAFTAR TABEL with dot leaders."""
    margins = (
        profile.rules.margin_left_cm,
        profile.rules.margin_top_cm,
        profile.rules.margin_right_cm,
        profile.rules.margin_bottom_cm,
    )
    add_new_page_section(doc, margins_cm=margins, page_num_fmt="lowerRoman", start=1, position="footer_center")

    _add_styled_p(doc, "DAFTAR ISI", "ChapterHeading")
    p_hal = doc.add_paragraph()
    p_hal.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_hal.paragraph_format.space_after = Pt(6)
    r_hal = p_hal.add_run("Halaman")
    r_hal.font.name = "Times New Roman"
    r_hal.font.size = Pt(12)
    r_hal.font.bold = True

    for idx, item in enumerate(profile.toc_items):
        next_lvl = profile.toc_items[idx + 1].level if idx + 1 < len(profile.toc_items) else 1
        # Enforce Catatan Tambahan TOC spacing: antar bab 2 spasi (~12pt), anak bab 1.5 spasi (~6pt), cucu bab 1 spasi (~2pt)
        if item.level == 1 and next_lvl == 1:
            sa = 12.0
        elif item.level == 3:
            sa = 2.0
        else:
            sa = 6.0
        indent = {1: 0.0, 2: 0.8, 3: 1.6}.get(item.level, 0.0)
        add_dot_leader_entry(
            doc,
            label=item.title,
            page_ref=item.page_ref,
            indent_cm=indent,
            space_after_pt=sa,
            line_spacing=1.0,
        )

    if profile.table_specs:
        doc.add_page_break()
        _add_styled_p(doc, "DAFTAR TABEL", "ChapterHeading")
        p_hal2 = doc.add_paragraph()
        p_hal2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_hal2.paragraph_format.space_after = Pt(6)
        r_hal2 = p_hal2.add_run("Halaman")
        r_hal2.font.name = "Times New Roman"
        r_hal2.font.size = Pt(12)
        r_hal2.font.bold = True

        for t in profile.table_specs:
            label = f"{t.number}.\t{t.title}" if False else f"{t.number}.  {t.title}"
            add_dot_leader_entry(
                doc,
                label=label,
                page_ref=t.page_ref or str(18 + (t.number // 4)),
                indent_cm=0.7,
                hanging_cm=0.7,
                space_after_pt=6.0,
                line_spacing=1.0,
                italic_terms=t.italic_terms,
            )


def _add_fistan_body(doc: Document, profile: DocumentProfile, mode: str) -> None:
    """Section 3 (Arabic 1, 2...): PENDAHULUAN through LAMPIRAN."""
    margins = (
        profile.rules.margin_left_cm,
        profile.rules.margin_top_cm,
        profile.rules.margin_right_cm,
        profile.rules.margin_bottom_cm,
    )
    add_new_page_section(doc, margins_cm=margins, page_num_fmt="decimal", start=1, position="header_right")

    # 1. PENDAHULUAN
    _add_styled_p(doc, "PENDAHULUAN", "ChapterHeading")
    _add_styled_p(doc, "Latar Belakang", "SubHeading")
    if mode == "jinja":
        _add_styled_p(doc, "{%p for para in latar_belakang_paragraphs %}", "BodyIndent")
        _add_styled_p(doc, "{{ para }}", "BodyIndent")
        _add_styled_p(doc, "{%p endfor %}", "BodyIndent")
    else:
        _add_styled_p(
            doc,
            "[PARAGRAF LATAR BELAKANG — Minimal 2 halaman A4, dilengkapi kutipan ilmiah (Penulis, Tahun)]",
            "BodyIndent",
        )

    _add_styled_p(doc, "Tujuan", "SubHeading")
    if mode == "jinja":
        _add_styled_p(doc, "{{ tujuan_intro }}", "BodyIndent")
        _add_styled_p(doc, "{%p for item in tujuan_list %}", "BodyPlain")
        _add_styled_p(doc, "{{ loop.index }}. {{ item }}", "BodyPlain")
        _add_styled_p(doc, "{%p endfor %}", "BodyPlain")
    else:
        _add_styled_p(
            doc,
            "Tujuan dari praktikum ini adalah untuk mengetahui sifat fisik tanah baik di lapangan maupun analisis di laboratorium, meliputi:",
            "BodyIndent",
        )
        for i, item in enumerate(profile.tujuan_items, start=1):
            _add_styled_p(doc, f"{i}. {item}, bertujuan [URAIKAN TUJUAN].", "BodyPlain")

    doc.add_page_break()

    # 2. TINJAUAN PUSTAKA
    _add_styled_p(doc, "TINJAUAN PUSTAKA", "ChapterHeading")
    if mode == "jinja":
        _add_styled_p(doc, "{%p for para in tinjauan_pustaka_paragraphs %}", "BodyIndent")
        _add_styled_p(doc, "{{ para }}", "BodyIndent")
        _add_styled_p(doc, "{%p endfor %}", "BodyIndent")
    else:
        _add_styled_p(
            doc,
            "[URAIAN TINJAUAN PUSTAKA — Minimal 3 halaman A4, mengutip minimal 5 sumber ilmiah dalam 10 tahun terakhir]",
            "BodyIndent",
        )

    doc.add_page_break()

    # 3. BAHAN DAN METODE
    _add_styled_p(doc, "BAHAN DAN METODE", "ChapterHeading")
    _add_styled_p(doc, "Bahan dan Alat", "SubHeading")
    _add_styled_p(doc, "Bahan", "SubSubHeading")
    _add_styled_p(doc, "Bahan yang digunakan pada praktikum ini adalah sebagai berikut:", "BodyIndent")
    if mode == "jinja":
        _add_styled_p(doc, "{%p for item in bahan_list %}", "BodyList")
        _add_styled_p(doc, "{{ loop.index }}.\t{{ item }}", "BodyList")
        _add_styled_p(doc, "{%p endfor %}", "BodyList")
    else:
        for i, b in enumerate(profile.bahan_items, start=1):
            _add_styled_p(doc, f"{i}.\t{b}", "BodyList")

    _add_styled_p(doc, "Alat", "SubSubHeading")
    _add_styled_p(doc, "Alat yang digunakan pada praktikum ini adalah sebagai berikut:", "BodyIndent")
    if mode == "jinja":
        _add_styled_p(doc, "{%p for item in alat_list %}", "BodyList")
        _add_styled_p(doc, "{{ loop.index }}.\t{{ item }}", "BodyList")
        _add_styled_p(doc, "{%p endfor %}", "BodyList")
    else:
        for i, a in enumerate(profile.alat_items, start=1):
            _add_styled_p(doc, f"{i}.\t{a}", "BodyList")

    _add_styled_p(doc, "Waktu dan Tempat", "SubHeading")
    if mode == "jinja":
        _add_styled_p(doc, "{{ waktu_tempat_lapangan }}", "BodyIndent")
        _add_styled_p(doc, "{{ waktu_tempat_lab }}", "BodyIndent")
    else:
        _add_styled_p(
            doc,
            "Praktikum lapangan dilaksanakan pada [TANGGAL PRAKTIKUM LAPANGAN] bertempat di [LOKASI PENGAMBILAN SAMPEL].",
            "BodyIndent",
        )
        _add_styled_p(
            doc,
            "Praktikum laboratorium dilaksanakan pada [TANGGAL PRAKTIKUM LAB] di Laboratorium Fisika, Kimia dan Biologi Jurusan Tanah Fakultas Pertanian Universitas Lambung Mangkurat Banjarbaru.",
            "BodyIndent",
        )

    _add_styled_p(doc, "Prosedur Kerja", "SubHeading")
    if mode == "jinja":
        _add_styled_p(doc, "{%p for proc in prosedur_sections %}", "BodyPlain")
        _add_styled_p(doc, "{{r proc.heading_rich }}", "SubSubHeading")
        _add_styled_p(doc, "{%p if proc.intro %}", "BodyIndent")
        _add_styled_p(doc, "{{ proc.intro }}", "BodyIndent")
        _add_styled_p(doc, "{%p endif %}", "BodyIndent")
        _add_styled_p(doc, "{%p for step in proc.steps %}", "BodyList")
        _add_styled_p(doc, "{{ loop.index }}.\t{{ step }}", "BodyList")
        _add_styled_p(doc, "{%p endfor %}", "BodyList")
        _add_styled_p(doc, "{%p endfor %}", "BodyPlain")
    else:
        for sec_title in profile.prosedur_sections:
            p_head = doc.add_paragraph(style="SubSubHeading")
            add_runs_with_italics(p_head, sec_title, size_pt=12.0, bold=True)
            _add_styled_p(doc, "1.\t[LANGKAH PROSEDUR KERJA]", "BodyList")

    doc.add_page_break()

    # 4. HASIL DAN PEMBAHASAN
    _add_styled_p(doc, "HASIL DAN PEMBAHASAN", "ChapterHeading")
    _add_styled_p(doc, "Hasil", "SubHeading")
    _add_styled_p(
        doc,
        "Hasil pengamatan sifat fisik tanah di lapangan dan laboratorium disajikan pada Tabel 1 sampai dengan Tabel 14 berikut ini:",
        "BodyIndent",
    )

    for t in profile.table_specs:
        p_cap = doc.add_paragraph(style="TableCaption")
        add_runs_with_italics(p_cap, f"Tabel {t.number}. {t.title}", italic_terms=t.italic_terms, size_pt=12.0, bold=False)
        schema = FISTAN_TABLE_SCHEMAS.get(t.number, {"headers": ["No", "Parameter", "Hasil", "Keterangan"], "sample_rows": [["1", "[Parameter]", "[Nilai]", "[Ket]"]]})
        if mode == "jinja":
            add_native_data_table(doc, headers=schema["headers"], rows=[], jinja_loop_var=f"tables_data.t{t.number}")
        else:
            add_native_data_table(doc, headers=schema["headers"], rows=schema["sample_rows"], jinja_loop_var=None)

    _add_styled_p(doc, "Pembahasan", "SubHeading")
    if mode == "jinja":
        _add_styled_p(doc, "{%p for para in pembahasan_paragraphs %}", "BodyIndent")
        _add_styled_p(doc, "{{ para }}", "BodyIndent")
        _add_styled_p(doc, "{%p endfor %}", "BodyIndent")
    else:
        _add_styled_p(
            doc,
            "[URAIAN PEMBAHASAN HASIL PRAKTIKUM — Kaitkan angka pengamatan dengan literatur ilmiah (Penulis, Tahun)]",
            "BodyIndent",
        )

    doc.add_page_break()

    # 5. KESIMPULAN DAN SARAN
    _add_styled_p(doc, "KESIMPULAN DAN SARAN", "ChapterHeading")
    _add_styled_p(doc, "Kesimpulan", "SubHeading")
    if mode == "jinja":
        _add_styled_p(doc, "Berdasarkan hasil praktikum yang telah dilaksanakan, dapat diperoleh kesimpulan sebagai berikut:", "BodyIndent")
        _add_styled_p(doc, "{%p for item in kesimpulan_list %}", "BodyPlain")
        _add_styled_p(doc, "{{ loop.index }}. {{ item }}", "BodyPlain")
        _add_styled_p(doc, "{%p endfor %}", "BodyPlain")
    else:
        _add_styled_p(doc, "Berdasarkan hasil praktikum yang telah dilaksanakan, dapat diperoleh kesimpulan sebagai berikut:", "BodyIndent")
        _add_styled_p(doc, "1. [KESIMPULAN PERTAMA]", "BodyPlain")
        _add_styled_p(doc, "2. [KESIMPULAN KEDUA]", "BodyPlain")

    _add_styled_p(doc, "Saran", "SubHeading")
    if mode == "jinja":
        _add_styled_p(doc, "{{ saran_text }}", "BodyIndent")
    else:
        _add_styled_p(doc, "[SARAN UNTUK PRAKTIKUM BERIKUTNYA]", "BodyIndent")

    doc.add_page_break()

    # 6. DAFTAR PUSTAKA
    _add_styled_p(doc, "DAFTAR PUSTAKA", "ChapterHeading")
    if mode == "jinja":
        _add_styled_p(doc, "{%p for ref in daftar_pustaka_rich %}", "Bibliography")
        _add_styled_p(doc, "{{r ref }}", "Bibliography")
        _add_styled_p(doc, "{%p endfor %}", "Bibliography")
    else:
        p1 = doc.add_paragraph(style="Bibliography")
        add_runs_with_italics(
            p1,
            "Agus, C. 2010. Petunjuk Praktikum Ilmu Tanah. Fakultas Pertanian UGM.",
            italic_terms=["Petunjuk Praktikum Ilmu Tanah"],
        )
        p2 = doc.add_paragraph(style="Bibliography")
        add_runs_with_italics(
            p2,
            "Agus, F. dan I. G. M. Subiksa. 2008. Lahan Gambut: Potensi untuk Pertanian dan Aspek Lingkungan. Balai Penelitian Tanah dan World Agroforestry Centre (ICRAF). Bogor.",
            italic_terms=["Lahan Gambut: Potensi untuk Pertanian dan Aspek Lingkungan"],
        )

    doc.add_page_break()

    # 7. LAMPIRAN
    _add_styled_p(doc, "LAMPIRAN", "ChapterHeading")
    if mode == "jinja":
        _add_styled_p(doc, "{{ lampiran_text }}", "BodyPlain")
    else:
        _add_styled_p(doc, "[LAMPIRAN DOKUMENTASI DAN PERHITUNGAN LENGKAP PRAKTIKUM]", "BodyPlain")


def _add_generic_body(doc: Document, profile: DocumentProfile, mode: str) -> None:
    """Fallback body builder for arbitrary uploaded PDFs that are not ULM FISTAN."""
    margins = (
        profile.rules.margin_left_cm,
        profile.rules.margin_top_cm,
        profile.rules.margin_right_cm,
        profile.rules.margin_bottom_cm,
    )
    add_new_page_section(doc, margins_cm=margins, page_num_fmt="decimal", start=1, position="header_right")

    for sec in profile.generic_sections:
        style = "ChapterHeading" if sec.level == 1 else "SubHeading"
        _add_styled_p(doc, sec.title, style)
        if mode == "jinja":
            _add_styled_p(doc, "{%p for para in tinjauan_pustaka_paragraphs %}", "BodyIndent")
            _add_styled_p(doc, "{{ para }}", "BodyIndent")
            _add_styled_p(doc, "{%p endfor %}", "BodyIndent")
            break
        for para in sec.paragraphs[:4]:
            _add_styled_p(doc, para, "BodyIndent")

    if mode == "jinja":
        _add_styled_p(doc, "HASIL DAN PEMBAHASAN", "ChapterHeading")
        _add_styled_p(doc, "{%p for para in pembahasan_paragraphs %}", "BodyIndent")
        _add_styled_p(doc, "{{ para }}", "BodyIndent")
        _add_styled_p(doc, "{%p endfor %}", "BodyIndent")

        _add_styled_p(doc, "KESIMPULAN", "ChapterHeading")
        _add_styled_p(doc, "{%p for item in kesimpulan_list %}", "BodyPlain")
        _add_styled_p(doc, "{{ loop.index }}. {{ item }}", "BodyPlain")
        _add_styled_p(doc, "{%p endfor %}", "BodyPlain")

    for t in profile.table_specs:
        _add_styled_p(doc, f"Tabel {t.number}. {t.title}", "TableCaption")
        add_native_data_table(doc, headers=t.headers or ["Kolom 1", "Kolom 2"], rows=t.rows)

    _add_styled_p(doc, "DAFTAR PUSTAKA", "ChapterHeading")
    if mode == "jinja":
        _add_styled_p(doc, "{%p for ref in daftar_pustaka_rich %}", "Bibliography")
        _add_styled_p(doc, "{{r ref }}", "Bibliography")
        _add_styled_p(doc, "{%p endfor %}", "Bibliography")
    else:
        _add_styled_p(doc, "[DAFTAR PUSTAKA STANDAR AKADEMIK]", "Bibliography")


def _build_template_docx(profile: DocumentProfile, out_path: Path, mode: str) -> Path:
    doc = Document()
    configure_global_styles(doc, profile)
    _add_cover_and_pengesahan(doc, profile, mode=mode)
    _add_front_matter_roman(doc, profile)
    if profile.mode == "fistan_academic":
        _add_fistan_body(doc, profile, mode=mode)
    else:
        _add_generic_body(doc, profile, mode=mode)

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path


def verify_pure_docx(docx_path: Path, is_template: bool = False) -> VerificationReport:
    """Inspect raw OOXML inside .docx to verify zero floating containers, A4 4-3-3-3, and clean text."""
    docx_path = Path(docx_path)
    txbx_count = 0
    anchor_count = 0
    vml_shape_count = 0
    frame_pr_count = 0
    inline_image_count = 0
    native_table_count = 0
    all_text_parts: list[str] = []
    sections_audit: list[SectionAudit] = []

    with zipfile.ZipFile(docx_path, "r") as zf:
        xml_names = [
            n
            for n in zf.namelist()
            if n == "word/document.xml" or re.match(r"word/(header|footer)\d*\.xml$", n)
        ]
        for name in xml_names:
            raw = zf.read(name)
            root = ET.fromstring(raw)
            for elem in root.iter():
                tag = elem.tag.split("}")[-1]
                if tag == "txbxContent":
                    txbx_count += 1
                elif tag == "anchor":
                    anchor_count += 1
                elif tag in ("shape", "textbox"):
                    vml_shape_count += 1
                elif tag == "framePr":
                    frame_pr_count += 1
                elif tag == "inline":
                    inline_image_count += 1
                elif tag == "tbl" and name == "word/document.xml":
                    native_table_count += 1
                elif tag == "t" and elem.text:
                    all_text_parts.append(elem.text)

            if name == "word/document.xml":
                for s_idx, sect_pr in enumerate(root.iter()):
                    if sect_pr.tag.split("}")[-1] != "sectPr":
                        continue
                    pg_sz = None
                    pg_mar = None
                    pg_num = None
                    for child in sect_pr:
                        ctag = child.tag.split("}")[-1]
                        if ctag == "pgSz":
                            pg_sz = child.attrib
                        elif ctag == "pgMar":
                            pg_mar = child.attrib
                        elif ctag == "pgNumType":
                            pg_num = child.attrib

                    def _twip(d: dict | None, key: str) -> float:
                        if not d:
                            return 0.0
                        for k, v in d.items():
                            if k.endswith(key):
                                return round(int(v) * TWIPS_TO_CM, 2)
                        return 0.0

                    w_cm = _twip(pg_sz, "w")
                    h_cm = _twip(pg_sz, "h")
                    ml = _twip(pg_mar, "left")
                    mt = _twip(pg_mar, "top")
                    mr = _twip(pg_mar, "right")
                    mb = _twip(pg_mar, "bottom")
                    fmt = "none"
                    if pg_num:
                        for k, v in pg_num.items():
                            if k.endswith("fmt"):
                                fmt = v
                    is_a4_4333 = (
                        abs(w_cm - 21.0) <= 0.2
                        and abs(h_cm - 29.7) <= 0.2
                        and abs(ml - 4.0) <= 0.2
                        and abs(mt - 3.0) <= 0.2
                        and abs(mr - 3.0) <= 0.2
                        and abs(mb - 3.0) <= 0.2
                    )
                    sections_audit.append(
                        SectionAudit(
                            index=len(sections_audit) + 1,
                            width_cm=w_cm,
                            height_cm=h_cm,
                            margin_left_cm=ml,
                            margin_top_cm=mt,
                            margin_right_cm=mr,
                            margin_bottom_cm=mb,
                            page_num_fmt=fmt,
                            is_a4_4333=is_a4_4333,
                        )
                    )

    joined_text = " ".join(all_text_parts)
    low_text = joined_text.lower()
    leaked = [s for s in FORBIDDEN_CALLOUT_STRINGS if s in low_text]
    unrendered_jinja: list[str] = []
    if not is_template:
        unrendered_jinja = re.findall(r"(\{\{.*?\}\}|\{%.*?%\})", joined_text)

    passed = (
        txbx_count == 0
        and anchor_count == 0
        and vml_shape_count == 0
        and frame_pr_count == 0
        and len(leaked) == 0
        and (is_template or len(unrendered_jinja) == 0)
        and all(s.is_a4_4333 for s in sections_audit)
    )
    return VerificationReport(
        docx_path=str(docx_path),
        txbx_count=txbx_count,
        anchor_count=anchor_count,
        vml_shape_count=vml_shape_count,
        frame_pr_count=frame_pr_count,
        inline_image_count=inline_image_count,
        native_table_count=native_table_count,
        leaked_callouts=leaked,
        unrendered_jinja_tags=unrendered_jinja,
        sections_audit=sections_audit,
        passed=passed,
    )


def deconstruct_pdf_to_templates(
    pdf_path: Path,
    out_dir: Path,
    assets_dir: Path,
    stem_override: str | None = None,
) -> DeconstructResult:
    """Deconstruct PDF into pure *_HUMAN.docx and *_JINJA.docx templates and verify both."""
    profile = profile_pdf(pdf_path=pdf_path, assets_dir=assets_dir, slug_override=stem_override)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    stem = profile.slug
    human_path = out_dir / f"{stem}_HUMAN.docx"
    jinja_path = out_dir / f"{stem}_JINJA.docx"
    profile_path = out_dir / f"{stem}_profile.json"

    _build_template_docx(profile, human_path, mode="human")
    _build_template_docx(profile, jinja_path, mode="jinja")
    save_profile_json(profile, profile_path)

    human_v = verify_pure_docx(human_path, is_template=True)
    jinja_v = verify_pure_docx(jinja_path, is_template=True)

    return DeconstructResult(
        profile=profile,
        human_docx_path=str(human_path),
        jinja_docx_path=str(jinja_path),
        profile_json_path=str(profile_path),
        human_verification=human_v,
        jinja_verification=jinja_v,
    )
