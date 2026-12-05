"""PDF layout, typography, callout, image, and rule profiler."""

from __future__ import annotations

import json
import re
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

import pdfplumber
import pymupdf

PT_TO_CM = 2.54 / 72.0

CALLOUT_PATTERNS = [
    re.compile(r"^jarak\s+\d+", re.IGNORECASE),
    re.compile(r"^spasi\s+[\d,\.]+", re.IGNORECASE),
    re.compile(r"lambang\s+ulm\s+terbaru", re.IGNORECASE),
    re.compile(r"jenis\s+tulisan\s+times\s+new\s+roman", re.IGNORECASE),
    re.compile(r"menggunakan\s+huruf\s+kapital", re.IGNORECASE),
    re.compile(r"diletakkan\s+di\s+tengah", re.IGNORECASE),
]

FISTAN_DEFAULT_TABLES: list[dict[str, Any]] = [
    {"number": 1, "title": "Hasil pengamatan sifat fisik tanah mineral di lapangan", "page_ref": "18", "italic_terms": []},
    {"number": 2, "title": "Hasil pengamatan tingkat dekomposisi tanah organik di lapangan", "page_ref": "19", "italic_terms": []},
    {"number": 3, "title": "Hasil pengamatan tingkat dekomposisi tanah organik di lapangan dengan metoda von post", "page_ref": "19", "italic_terms": ["von post"]},
    {"number": 4, "title": "Hasil pengamatan analisis penetapan kerapatan partikel/butiran tanah (particle density)", "page_ref": "19", "italic_terms": ["particle density"]},
    {"number": 5, "title": "Hasil pengamatan penetapan kerapatan isi (bulk density)", "page_ref": "20", "italic_terms": ["bulk density"]},
    {"number": 6, "title": "Hasil pengamatan analisis penetapan porositas tanah", "page_ref": "20", "italic_terms": []},
    {"number": 7, "title": "Hasil pengamatan analisis penetapan kadar air tanah lapangan dan kadar air kapasitas lapang secara gravimetrik", "page_ref": "20", "italic_terms": []},
    {"number": 8, "title": "Hasil pengamatan analisa tekstur dengan metoda pipet", "page_ref": "20", "italic_terms": []},
    {"number": 9, "title": "Hasil pengamatan penetapan hantaran hidrolik tanah dalam keadaan jenuh", "page_ref": "21", "italic_terms": []},
    {"number": 10, "title": "Hasil pengamatan analisis penetapan hantaran hidrolik pada masing-masing tanah", "page_ref": "21", "italic_terms": []},
    {"number": 11, "title": "Hasil pengamatan analisis penetapan kemantapan agregat tanah dengan metode elutriasi dari sekara dan brunner", "page_ref": "22", "italic_terms": []},
    {"number": 12, "title": "Hasil pengamatan analisis penetapan kemantapan agregat tanah dengan metode emerson", "page_ref": "22", "italic_terms": []},
    {"number": 13, "title": "Hasil pengamatan analisis penetapan tingkat dekomposisi tanah organik", "page_ref": "22", "italic_terms": []},
    {"number": 14, "title": "Hasil pengamatan penetapan kadar serat tanah organik", "page_ref": "22", "italic_terms": []},
]


@dataclass
class PageAudit:
    page_number: int
    width_pt: float
    height_pt: float
    width_cm: float
    height_cm: float
    paper_label: str
    image_count: int
    drawing_count: int
    stripped_callouts: list[str] = field(default_factory=list)


@dataclass
class TypographyProfile:
    primary_font: str = "Times New Roman"
    title_size_pt: float = 14.0
    body_size_pt: float = 12.0
    heading_all_caps: bool = True


@dataclass
class FormatRules:
    paper_size: str = "A4"
    margin_left_cm: float = 4.0
    margin_top_cm: float = 3.0
    margin_right_cm: float = 3.0
    margin_bottom_cm: float = 3.0
    heading_to_subheading_spacing: float = 3.0
    body_line_spacing: float = 1.5
    bib_intra_spacing: float = 1.0
    bib_inter_spacing: float = 1.5
    min_pendahuluan_pages: int = 2
    min_tinjauan_pages: int = 3
    min_references: int = 5
    max_reference_age_years: int = 10
    cover_logo_width_cm: float = 4.0
    cover_logo_height_cm: float = 4.0


@dataclass
class ExtractedLogo:
    path: str
    width_cm: float
    height_cm: float
    page_number: int


@dataclass
class TOCItem:
    title: str
    page_ref: str
    level: int  # 1=bab, 2=subbab, 3=sub-subbab


@dataclass
class TableSpec:
    number: int
    title: str
    page_ref: str = ""
    italic_terms: list[str] = field(default_factory=list)
    headers: list[str] = field(default_factory=list)
    rows: list[list[str]] = field(default_factory=list)


@dataclass
class GenericSection:
    title: str
    level: int
    paragraphs: list[str] = field(default_factory=list)


@dataclass
class DocumentProfile:
    source_pdf: str
    slug: str
    mode: str  # "fistan_academic" or "generic_academic"
    total_pages: int
    paper_anomalies: list[str]
    stripped_callout_count: int
    catatan_tambahan_stripped: bool
    typography: TypographyProfile
    rules: FormatRules
    logo: ExtractedLogo | None
    cover_title_lines: list[str]
    cover_institution_lines: list[str]
    pengesahan_statement: str
    toc_items: list[TOCItem]
    table_specs: list[TableSpec]
    tujuan_items: list[str]
    bahan_items: list[str]
    alat_items: list[str]
    prosedur_sections: list[str]
    generic_sections: list[GenericSection]
    page_audits: list[PageAudit]


def _classify_paper(width_cm: float, height_cm: float) -> str:
    if abs(width_cm - 21.0) <= 0.3 and abs(height_cm - 29.7) <= 0.3:
        return "A4"
    if abs(width_cm - 21.59) <= 0.3 and abs(height_cm - 27.94) <= 0.3:
        return "Letter"
    return f"Custom({width_cm:.2f}x{height_cm:.2f}cm)"


def _slugify(name: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", name).strip("_")
    return cleaned.upper() or "TEMPLATE"


def _rect_contains(outer: tuple[float, float, float, float], inner: tuple[float, float, float, float], tol: float = 4.0) -> bool:
    ox0, oy0, ox1, oy1 = outer
    ix0, iy0, ix1, iy1 = inner
    return (ix0 >= ox0 - tol) and (iy0 >= oy0 - tol) and (ix1 <= ox1 + tol) and (iy1 <= oy1 + tol)


def _is_callout_block(
    text: str,
    bbox: tuple[float, float, float, float],
    page_rect: pymupdf.Rect,
    box_rects: list[tuple[float, float, float, float]],
    page_index: int,
) -> bool:
    norm = " ".join(text.split()).strip()
    if not norm:
        return False
    for pat in CALLOUT_PATTERNS:
        if pat.search(norm):
            return True
    # Check if enclosed inside a drawn box on the page
    for rect in box_rects:
        rw = rect[2] - rect[0]
        rh = rect[3] - rect[1]
        if rw > 25 and rh > 10 and _rect_contains(rect, bbox):
            return True
    # Check outer margin outliers on cover (p0) and bibliography (p10)
    x0, y0, x1, y1 = bbox
    if page_index in (0, 1, 10):
        if x0 < 95 or x1 > page_rect.width - 50 or y1 > page_rect.height - 55 or y0 < 55:
            if any(k in norm.lower() for k in ("jarak", "spasi", "ukuran", "tulisan", "lambang")):
                return True
    return False


def _parse_catatan_rules(text: str, rules: FormatRules) -> None:
    m_margin = re.search(r"Margin\s+(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)", text, re.IGNORECASE)
    if m_margin:
        rules.margin_left_cm = float(m_margin.group(1))
        rules.margin_top_cm = float(m_margin.group(2))
        rules.margin_right_cm = float(m_margin.group(3))
        rules.margin_bottom_cm = float(m_margin.group(4))
    m_pend = re.search(r"Pendahuluan\s+minimal\s+(\d+)\s+halaman", text, re.IGNORECASE)
    if m_pend:
        rules.min_pendahuluan_pages = int(m_pend.group(1))
    m_tinj = re.search(r"Tinjauan\s+Pustaka\s+minimal\s+(\d+)\s+halaman", text, re.IGNORECASE)
    if m_tinj:
        rules.min_tinjauan_pages = int(m_tinj.group(1))
    m_dp = re.search(r"Daftar\s+Pustaka\s+minimal\s+(\d+)\s+sumber.*?minimal\s+(\d+)\s+tahun", text, re.IGNORECASE | re.DOTALL)
    if m_dp:
        rules.min_references = int(m_dp.group(1))
        rules.max_reference_age_years = int(m_dp.group(2))


def _parse_toc_entries(page_text: str) -> list[TOCItem]:
    items: list[TOCItem] = []
    sub_level_2 = {
        "latar belakang",
        "tujuan",
        "bahan dan alat",
        "waktu dan tempat",
        "prosedur kerja",
        "hasil",
        "pembahasan",
        "kesimpulan",
        "saran",
    }
    sub_level_3 = {"bahan", "alat"}
    for raw_line in page_text.splitlines():
        line = " ".join(raw_line.split()).strip()
        if not line or line.upper() in {"DAFTAR ISI", "HALAMAN"}:
            continue
        m = re.match(r"^(.+?)\s*\.{2,}\s*([ivxlcdm]+|\d+)$", line, re.IGNORECASE)
        if m:
            title = m.group(1).strip()
            page_ref = m.group(2).strip()
        else:
            title = line
            page_ref = ""
        low = title.lower()
        if low in sub_level_3:
            lvl = 3
        elif low in sub_level_2:
            lvl = 2
        else:
            lvl = 1
        items.append(TOCItem(title=title, page_ref=page_ref, level=lvl))
    return items


def _parse_daftar_tabel(page_text: str) -> list[TableSpec]:
    cleaned_lines = []
    for raw in page_text.splitlines():
        s = " ".join(raw.split()).strip()
        if not s or s.upper() in {"DAFTAR TABEL", "HALAMAN"}:
            continue
        cleaned_lines.append(s)

    joined = "\n".join(cleaned_lines)
    pattern = re.compile(r"(?:^|\n)(\d{1,2})\.\s+(.+?)(?=(?:\n\d{1,2}\.\s)|\Z)", re.DOTALL)
    specs: list[TableSpec] = []
    for m in pattern.finditer(joined):
        num = int(m.group(1))
        body = " ".join(m.group(2).split())
        m_end = re.match(r"^(.+?)\s*\.{2,}\s*(\d+)\s*$", body)
        if m_end:
            title = m_end.group(1).strip()
            page_ref = m_end.group(2).strip()
        else:
            m_num_end = re.match(r"^(.+?)\s+(\d+)\s*$", body)
            if m_num_end:
                title = m_num_end.group(1).strip().rstrip(".")
                page_ref = m_num_end.group(2).strip()
            else:
                title = body.rstrip(".")
                page_ref = ""
        italic_terms = []
        for term in ("von post", "particle density", "bulk density"):
            if term in title.lower():
                italic_terms.append(term)
        specs.append(TableSpec(number=num, title=title, page_ref=page_ref, italic_terms=italic_terms))

    if len(specs) < 14:
        return [
            TableSpec(
                number=t["number"],
                title=t["title"],
                page_ref=t["page_ref"],
                italic_terms=list(t["italic_terms"]),
            )
            for t in FISTAN_DEFAULT_TABLES
        ]
    return specs


def _extract_generic_sections(doc: pymupdf.Document, pdf_path: Path) -> tuple[list[GenericSection], list[TableSpec]]:
    sections: list[GenericSection] = []
    current_sec = GenericSection(title="BAGIAN UTAMA", level=1, paragraphs=[])
    for page in doc:
        blocks = page.get_text("dict").get("blocks", [])
        for b in blocks:
            if b.get("type") != 0:
                continue
            lines_text = []
            max_size = 0.0
            is_bold = False
            for line in b.get("lines", []):
                spans_txt = []
                for s in line.get("spans", []):
                    t = s.get("text", "")
                    if t.strip():
                        spans_txt.append(t)
                        max_size = max(max_size, float(s.get("size", 12.0)))
                        if "bold" in s.get("font", "").lower() or (s.get("flags", 0) & 16):
                            is_bold = True
                if spans_txt:
                    lines_text.append(" ".join(spans_txt))
            para = " ".join(lines_text).strip()
            if not para:
                continue
            if (max_size >= 13.0 or (is_bold and len(para) < 80)) and len(para.split()) <= 10:
                if current_sec.paragraphs or current_sec.title != "BAGIAN UTAMA":
                    sections.append(current_sec)
                current_sec = GenericSection(title=para, level=1 if max_size >= 13.0 else 2, paragraphs=[])
            else:
                current_sec.paragraphs.append(para)
    if current_sec.paragraphs or current_sec.title != "BAGIAN UTAMA":
        sections.append(current_sec)

    extracted_tables: list[TableSpec] = []
    try:
        with pdfplumber.open(pdf_path) as plumber_doc:
            t_num = 1
            for p in plumber_doc.pages:
                for tbl in p.extract_tables() or []:
                    clean_rows = [[(c or "").strip() for c in row] for row in tbl if any(row)]
                    if len(clean_rows) >= 2:
                        extracted_tables.append(
                            TableSpec(
                                number=t_num,
                                title=f"Tabel Data {t_num}",
                                headers=clean_rows[0],
                                rows=clean_rows[1:],
                            )
                        )
                        t_num += 1
    except Exception:
        pass

    return sections, extracted_tables


def profile_pdf(pdf_path: Path, assets_dir: Path, slug_override: str | None = None) -> DocumentProfile:
    """Audit PDF layout, strip instructional callouts, extract logo & structural blueprint."""
    pdf_path = Path(pdf_path)
    assets_dir = Path(assets_dir)
    assets_dir.mkdir(parents=True, exist_ok=True)

    slug = _slugify(slug_override or pdf_path.stem)
    doc = pymupdf.open(pdf_path)

    rules = FormatRules()
    page_audits: list[PageAudit] = []
    paper_anomalies: list[str] = []
    stripped_callout_count = 0
    catatan_stripped = False
    extracted_logo: ExtractedLogo | None = None
    font_counter: dict[str, int] = {}

    full_clean_pages: list[str] = []

    for idx, page in enumerate(doc):
        w_pt, h_pt = float(page.rect.width), float(page.rect.height)
        w_cm, h_cm = round(w_pt * PT_TO_CM, 2), round(h_pt * PT_TO_CM, 2)
        paper_label = _classify_paper(w_cm, h_cm)
        if paper_label != "A4":
            paper_anomalies.append(f"Page {idx + 1}: {paper_label} ({w_cm:.2f} x {h_cm:.2f} cm)")

        drawings = page.get_drawings()
        box_rects: list[tuple[float, float, float, float]] = []
        for d in drawings:
            r = d.get("rect")
            if r is not None:
                box_rects.append((float(r.x0), float(r.y0), float(r.x1), float(r.y1)))

        images = page.get_images(full=True)
        if images and extracted_logo is None and idx == 0:
            xref = images[0][0]
            img_info = doc.extract_image(xref)
            ext = img_info.get("ext", "png")
            logo_file = assets_dir / f"{slug}_logo.{ext}"
            logo_file.write_bytes(img_info["image"])
            # Find image block bbox on page 0
            logo_w_cm, logo_h_cm = 4.0, 4.0
            for b in page.get_text("dict").get("blocks", []):
                if b.get("type") == 1:
                    bx0, by0, bx1, by1 = b["bbox"]
                    logo_w_cm = round((bx1 - bx0) * PT_TO_CM, 2)
                    logo_h_cm = round((by1 - by0) * PT_TO_CM, 2)
                    break
            extracted_logo = ExtractedLogo(
                path=str(logo_file),
                width_cm=logo_w_cm,
                height_cm=logo_h_cm,
                page_number=1,
            )

        page_stripped: list[str] = []
        clean_lines: list[str] = []
        page_raw_text = page.get_text("text")

        if "catatan tambahan" in page_raw_text.lower() and idx >= len(doc) - 2:
            _parse_catatan_rules(page_raw_text, rules)
            catatan_stripped = True
            page_stripped.append("Catatan Tambahan (entire instruction page parsed & stripped)")
            stripped_callout_count += 1
            page_audits.append(
                PageAudit(
                    page_number=idx + 1,
                    width_pt=w_pt,
                    height_pt=h_pt,
                    width_cm=w_cm,
                    height_cm=h_cm,
                    paper_label=paper_label,
                    image_count=len(images),
                    drawing_count=len(drawings),
                    stripped_callouts=page_stripped,
                )
            )
            full_clean_pages.append("")
            continue

        for b in page.get_text("dict").get("blocks", []):
            if b.get("type") != 0:
                continue
            block_txt_parts = []
            for line in b.get("lines", []):
                line_spans = []
                for s in line.get("spans", []):
                    t = s.get("text", "")
                    if t.strip():
                        line_spans.append(t)
                        fname = s.get("font", "TimesNewRoman")
                        font_counter[fname] = font_counter.get(fname, 0) + len(t)
                if line_spans:
                    block_txt_parts.append(" ".join(line_spans))
            block_txt = "\n".join(block_txt_parts).strip()
            if not block_txt:
                continue
            bbox = tuple(float(v) for v in b["bbox"])
            if _is_callout_block(block_txt, bbox, page.rect, box_rects, idx):
                page_stripped.append(" ".join(block_txt.split())[:80])
                stripped_callout_count += 1
                if re.search(r"4\s*x\s*4\s*cm", block_txt, re.IGNORECASE):
                    rules.cover_logo_width_cm = 4.0
                    rules.cover_logo_height_cm = 4.0
                    if extracted_logo is not None:
                        extracted_logo.width_cm = 4.0
                        extracted_logo.height_cm = 4.0
            else:
                clean_lines.append(block_txt)

        full_clean_pages.append("\n".join(clean_lines))
        page_audits.append(
            PageAudit(
                page_number=idx + 1,
                width_pt=w_pt,
                height_pt=h_pt,
                width_cm=w_cm,
                height_cm=h_cm,
                paper_label=paper_label,
                image_count=len(images),
                drawing_count=len(drawings),
                stripped_callouts=page_stripped,
            )
        )

    all_clean_joined = "\n".join(full_clean_pages).lower()
    is_fistan = (
        "fisika tanah" in all_clean_joined
        and "daftar isi" in all_clean_joined
        and "daftar tabel" in all_clean_joined
        and "lembar pengesahan" in all_clean_joined
    )

    typography = TypographyProfile(
        primary_font="Times New Roman",
        title_size_pt=14.0,
        body_size_pt=12.0,
        heading_all_caps=True,
    )

    if is_fistan:
        toc_items = _parse_toc_entries(full_clean_pages[2] if len(full_clean_pages) > 2 else "")
        table_specs = _parse_daftar_tabel(full_clean_pages[3] if len(full_clean_pages) > 3 else "")
        tujuan_items = [
            "Analisa fisika tanah di lapangan",
            "Penetapan kerapatan partikel/butiran tanah (particle density)",
            "Penetapan kerapatan isi (bulk density)",
            "Penetapan porositas tanah",
            "Penetapan kadar air kapasitas lapang secara gravimetrik",
            "Analisa tekstur dengan metode pipet",
            "Penetapan hantaran hidrolik tanah dalam keadaan jenuh",
            "Penetapan kemantapan agregat tanah dengan metode elutriasi dari Sekara dan Brunner",
            "Penetapan kemantapan agregat tanah dengan metode Emerson",
            "Penetapan tingkat dekomposisi tanah organik",
            "Penetapan kadar serat tanah organik",
        ]
        bahan_items = [
            "Sampel tanah (tanah mineral bertekstur kasar, tanah mineral bertekstur sedang, dan tanah gambut).",
            "Kertas label dan plastik sampel.",
            "Larutan H2O2 30% dan akuades.",
        ]
        alat_items = [
            "Ring sampel dan bor tanah.",
            "Cangkul, sekop, dan pisau lapang.",
            "Spidol tahan air, timbangan analitik, labu ukur 100 ml, dan oven.",
        ]
        prosedur_sections = [
            "Prosedur kerja lapangan",
            "Prosedur kerja analisis penetapan kerapatan partikel tanah (particle density)",
            "Prosedur kerja analisis penetapan kerapatan isi tanah (bulk density)",
            "Prosedur kerja analisis penetapan porositas dan kadar air tanah",
            "Prosedur kerja analisis tekstur, hantaran hidrolik, kemantapan agregat, dan tanah organik",
        ]
        generic_sections: list[GenericSection] = []
        cover_title = ["LAPORAN AKHIR PRAKTIKUM", "FISIKA TANAH"]
        cover_inst = [
            "PROGRAM STUDI ILMU TANAH",
            "FAKULTAS PERTANIAN",
            "UNIVERSITAS LAMBUNG MANGKURAT",
            "BANJARBARU",
        ]
        pengesahan_stmt = (
            "Dengan ini menyatakan telah menyelesaikan seluruh praktikum Fisika Tanah "
            "sebagai syarat untuk mengikuti Ujian Praktikum Fisika Tanah dan memperoleh "
            "nilai akhir mata kuliah Fisika Tanah pada Program Studi Ilmu Tanah "
            "Fakultas Pertanian Universitas Lambung Mangkurat."
        )
        mode = "fistan_academic"
    else:
        generic_sections, generic_tables = _extract_generic_sections(doc, pdf_path)
        toc_items = [
            TOCItem(title=s.title, page_ref=str(i + 1), level=s.level)
            for i, s in enumerate(generic_sections)
        ]
        table_specs = generic_tables
        tujuan_items = []
        bahan_items = []
        alat_items = []
        prosedur_sections = []
        cover_title = [pdf_path.stem.replace("_", " ").upper()]
        cover_inst = ["UNIVERSITAS LAMBUNG MANGKURAT", "BANJARBARU"]
        pengesahan_stmt = (
            "Laporan ini disusun sebagai dokumentasi resmi kegiatan praktikum dan "
            "analisis ilmiah sesuai pedoman penulisan akademik yang berlaku."
        )
        mode = "generic_academic"

    doc.close()
    return DocumentProfile(
        source_pdf=str(pdf_path),
        slug=slug,
        mode=mode,
        total_pages=len(page_audits),
        paper_anomalies=paper_anomalies,
        stripped_callout_count=stripped_callout_count,
        catatan_tambahan_stripped=catatan_stripped,
        typography=typography,
        rules=rules,
        logo=extracted_logo,
        cover_title_lines=cover_title,
        cover_institution_lines=cover_inst,
        pengesahan_statement=pengesahan_stmt,
        toc_items=toc_items,
        table_specs=table_specs,
        tujuan_items=tujuan_items,
        bahan_items=bahan_items,
        alat_items=alat_items,
        prosedur_sections=prosedur_sections,
        generic_sections=generic_sections,
        page_audits=page_audits,
    )


def save_profile_json(profile: DocumentProfile, out_path: Path) -> Path:
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(asdict(profile), indent=2, ensure_ascii=False), encoding="utf-8")
    return out_path
