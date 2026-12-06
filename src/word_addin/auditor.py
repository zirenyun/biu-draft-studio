"""Active Word document auditor: Pure OOXML compliance + heuristic Indonesian/APA citation sync."""

from __future__ import annotations

import io
import re
import uuid
import zipfile
from dataclasses import asdict
from pathlib import Path
from typing import Any

from docx import Document
from lxml import etree

from src.deconstructor.slot_synthesizer import VerificationReport, verify_pure_docx

BASE_DIR = Path(__file__).resolve().parents[2]
TMP_DIR = BASE_DIR / ".tmp"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"

BIB_HEADING_RE = re.compile(
    r"^(?:daftar\s+pustaka|referensi|references|bibliography|daftar\s+referensi)\b",
    re.IGNORECASE,
)
APPENDIX_HEADING_RE = re.compile(r"^(?:lampiran|appendix|appendices)\b", re.IGNORECASE)

# Parenthetical citations like (Rahman, 2023), (Rahman dan Sari, 2022), (Rahman et al., 2021a; Sari, 2020)
PAREN_BLOCK_RE = re.compile(r"\(([^()]{4,180})\)")
SINGLE_PAREN_CITE_RE = re.compile(
    r"^(?:(?:lihat|cf\.?|e\.g\.?|dalam|mis\.?|see)\s+)?([A-Z][A-Za-zÀ-ÿ\-\'\s\.&]+?),\s*(\d{4}[a-z]?)$"
)
# Narrative citations like Rahman (2023), Rahman dan Sari (2022), Rahman et al. (2021a), Rahman dkk. (2020)
NARRATIVE_CITE_RE = re.compile(
    r"\b([A-Z][A-Za-zÀ-ÿ\-\']+(?:\s+(?:dan|&|and)\s+[A-Z][A-Za-zÀ-ÿ\-\']+|\s+(?:et\s+al\.|dkk\.?))?)\s*\((\d{4}[a-z]?)\)"
)
DOI_RE = re.compile(r"(?:https?://(?:dx\.)?doi\.org/|doi:\s*|10\.\d{4,9}/[^\s,;]+)", re.IGNORECASE)

NON_AUTHOR_WORDS = {
    "tabel",
    "table",
    "gambar",
    "figure",
    "fig",
    "lampiran",
    "bab",
    "persamaan",
    "rumus",
    "halaman",
    "tahun",
    "bulan",
    "januari",
    "februari",
    "maret",
    "april",
    "mei",
    "juni",
    "juli",
    "agustus",
    "september",
    "oktober",
    "november",
    "desember",
    "undang",
    "peraturan",
    "pasal",
    "ayat",
    "nomor",
    "no",
    "skala",
    "kelas",
    "metode",
    "sampel",
    "lokasi",
}


def _normalize_surname(author_chunk: str) -> str:
    clean = re.sub(r"\b(et\s+al\.?|dkk\.?)\b", "", author_chunk, flags=re.IGNORECASE).strip(" ,.;:")
    clean = re.split(r"\s+(?:dan|and|&)\s+|,", clean, maxsplit=1, flags=re.IGNORECASE)[0].strip(" ,.;:")
    tokens = [t.strip(".,;:") for t in clean.split() if t.strip(".,;:")]
    if not tokens:
        return ""
    lead = tokens[0].lower()
    if lead in NON_AUTHOR_WORDS or len(lead) < 2:
        return ""
    return lead


def _extract_trapped_textbox_snippets(docx_bytes: bytes) -> list[str]:
    snippets: list[str] = []
    seen: set[str] = set()
    with zipfile.ZipFile(io.BytesIO(docx_bytes), "r") as zf:
        xml_names = [
            n
            for n in zf.namelist()
            if n == "word/document.xml"
            or (n.startswith("word/header") and n.endswith(".xml"))
            or (n.startswith("word/footer") and n.endswith(".xml"))
        ]
        for name in xml_names:
            try:
                root = etree.fromstring(zf.read(name))
            except Exception:
                continue
            for txbx in root.iter(f"{{{W_NS}}}txbxContent"):
                # Skip fallback duplicates inside mc:Fallback when mc:Choice already covered them
                anc_tags = [a.tag for a in txbx.iterancestors()]
                if f"{{{MC_NS}}}Fallback" in anc_tags:
                    continue
                txt = " ".join("".join(p.itertext()).strip() for p in txbx.findall(f"{{{W_NS}}}p")).strip()
                if txt:
                    short = txt[:110] + ("..." if len(txt) > 110 else "")
                    if short not in seen:
                        seen.add(short)
                        snippets.append(short)
    return snippets[:15]


def _audit_heuristic_citations(docx_bytes: bytes) -> dict[str, Any]:
    doc = Document(io.BytesIO(docx_bytes))
    body_paras: list[str] = []
    bib_paras: list[str] = []

    in_bib = False
    has_bib_section = False
    for p in doc.paragraphs:
        txt = " ".join(p.text.split()).strip()
        if not txt:
            continue
        if not in_bib and BIB_HEADING_RE.match(txt) and len(txt) <= 45:
            in_bib = True
            has_bib_section = True
            continue
        if in_bib and APPENDIX_HEADING_RE.match(txt) and len(txt) <= 45:
            in_bib = False
            continue
        if in_bib:
            bib_paras.append(txt)
        else:
            body_paras.append(txt)

    # Also scan tables for body citations
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                ct = " ".join(cell.text.split()).strip()
                if ct:
                    body_paras.append(ct)

    body_text = "\n".join(body_paras)

    # Extract body citations: map (surname, year_base) -> display label
    body_cites: dict[tuple[str, str], str] = {}
    for block in PAREN_BLOCK_RE.findall(body_text):
        for chunk in block.split(";"):
            c = chunk.strip()
            m = SINGLE_PAREN_CITE_RE.match(c)
            if not m:
                continue
            auth_raw, yr_raw = m.group(1).strip(), m.group(2).strip()
            surname = _normalize_surname(auth_raw)
            if not surname:
                continue
            yr_base = yr_raw[:4]
            if not (1900 <= int(yr_base) <= 2099):
                continue
            key = (surname, yr_base)
            if key not in body_cites:
                body_cites[key] = f"({auth_raw}, {yr_raw})"

    for m in NARRATIVE_CITE_RE.finditer(body_text):
        auth_raw, yr_raw = m.group(1).strip(), m.group(2).strip()
        surname = _normalize_surname(auth_raw)
        if not surname:
            continue
        yr_base = yr_raw[:4]
        if not (1900 <= int(yr_base) <= 2099):
            continue
        key = (surname, yr_base)
        if key not in body_cites:
            body_cites[key] = f"{auth_raw} ({yr_raw})"

    # Parse bibliography entries
    bib_entries: dict[tuple[str, str], str] = {}
    entries_missing_doi: list[str] = []
    for entry in bib_paras:
        if len(entry) < 15:
            continue
        m_yr = re.search(r"\b((?:19|20)\d{2})[a-z]?\b", entry)
        if not m_yr:
            continue
        yr_base = m_yr.group(1)
        lead_chunk = entry[: m_yr.start()].strip(" .,;:-()")
        surname = _normalize_surname(lead_chunk)
        if not surname:
            continue
        key = (surname, yr_base)
        if key not in bib_entries:
            bib_entries[key] = entry
        if not DOI_RE.search(entry):
            entries_missing_doi.append(entry[:120] + ("..." if len(entry) > 120 else ""))

    orphan_citations: list[dict[str, str]] = []
    for key, label in sorted(body_cites.items(), key=lambda kv: (kv[0][0], kv[0][1])):
        if key not in bib_entries:
            surname, yr = key
            orphan_citations.append(
                {
                    "citation": label,
                    "author": surname.title(),
                    "year": yr,
                    "suggested_query": f"{surname.title()} {yr}",
                }
            )

    uncited_bibliography: list[str] = []
    for key, entry in sorted(bib_entries.items(), key=lambda kv: (kv[0][0], kv[0][1])):
        if key not in body_cites:
            uncited_bibliography.append(entry[:130] + ("..." if len(entry) > 130 else ""))

    synced = (
        len(orphan_citations) == 0
        and len(uncited_bibliography) == 0
        and (len(body_cites) > 0 or len(bib_entries) > 0)
    )

    return {
        "has_bibliography_section": has_bib_section,
        "body_citations_count": len(body_cites),
        "bib_entries_count": len(bib_entries),
        "orphan_citations": orphan_citations,
        "uncited_bibliography": uncited_bibliography,
        "entries_missing_doi": entries_missing_doi,
        "synced": synced,
    }


def audit_active_docx(docx_bytes: bytes, filename: str = "active.docx") -> dict[str, Any]:
    """Run full Pure OOXML + heuristic citation audit on raw .docx bytes."""
    TMP_DIR.mkdir(parents=True, exist_ok=True)
    tmp_path = TMP_DIR / f"audit_{uuid.uuid4().hex[:10]}.docx"
    try:
        tmp_path.write_bytes(docx_bytes)
        v_report: VerificationReport = verify_pure_docx(tmp_path, is_template=False)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)

    ooxml_dict = asdict(v_report)
    ooxml_dict["docx_path"] = filename
    trapped_snippets = _extract_trapped_textbox_snippets(docx_bytes)
    citation_audit = _audit_heuristic_citations(docx_bytes)

    issues: list[dict[str, Any]] = []
    score = 100

    floating_total = (
        v_report.txbx_count
        + v_report.anchor_count
        + v_report.vml_shape_count
        + v_report.frame_pr_count
    )
    if v_report.txbx_count > 0 or v_report.vml_shape_count > 0:
        score -= min(30, 12 + (v_report.txbx_count + v_report.vml_shape_count) * 4)
        issues.append(
            {
                "severity": "error",
                "code": "floating_textbox",
                "title": f"{v_report.txbx_count} text box & {v_report.vml_shape_count} VML shape mengambang",
                "detail": "Teks di dalam kotak mengambang mudah berantakan saat dibuka di versi Word berbeda. Klik Koreksi Otomatis untuk membongkarnya menjadi paragraf inline murni.",
            }
        )
    if v_report.anchor_count > 0:
        score -= min(20, 8 + v_report.anchor_count * 4)
        issues.append(
            {
                "severity": "error",
                "code": "floating_anchor",
                "title": f"{v_report.anchor_count} gambar/objek mengambang (wp:anchor)",
                "detail": "Gambar dengan posisi floating (wrap text) berisiko meloncat halaman. Koreksi Otomatis akan mengonversinya menjadi wp:inline.",
            }
        )
    if v_report.frame_pr_count > 0:
        score -= min(12, 6 + v_report.frame_pr_count * 3)
        issues.append(
            {
                "severity": "error",
                "code": "frame_pr",
                "title": f"{v_report.frame_pr_count} paragraf ber-frame (w:framePr)",
                "detail": "Frame paragraf lawas dapat merusak alur halaman. Koreksi Otomatis akan menghapus framePr.",
            }
        )

    bad_sections = [s for s in v_report.sections_audit if not s.is_a4_4333]
    if bad_sections:
        score -= min(25, 10 + len(bad_sections) * 5)
        sec_desc = ", ".join(
            f"Sec {s.index}: {s.width_cm}x{s.height_cm} cm ({s.margin_left_cm}-{s.margin_top_cm}-{s.margin_right_cm}-{s.margin_bottom_cm})"
            for s in bad_sections[:4]
        )
        issues.append(
            {
                "severity": "error",
                "code": "page_margin_drift",
                "title": f"{len(bad_sections)} section bukan A4 4-3-3-3 cm",
                "detail": f"Ditemukan penyimpangan ukuran kertas/margin ({sec_desc}). Koreksi Otomatis akan menyeragamkan semua section ke A4 21.0 x 29.7 cm (margin 4-3-3-3 cm).",
            }
        )

    if v_report.leaked_callouts:
        score -= min(15, 5 + len(v_report.leaked_callouts) * 3)
        issues.append(
            {
                "severity": "warning",
                "code": "leaked_callouts",
                "title": f"{len(v_report.leaked_callouts)} teks instruksi panduan tertinggal",
                "detail": f"Frasa panduan terdeteksi: {', '.join(v_report.leaked_callouts[:4])}.",
            }
        )

    if v_report.unrendered_jinja_tags:
        score -= 15
        issues.append(
            {
                "severity": "error",
                "code": "unrendered_jinja",
                "title": f"{len(v_report.unrendered_jinja_tags)} tag template belum terisi",
                "detail": "Masih ada tag {{ ... }} atau {% ... %} yang belum dirender.",
            }
        )

    orphans = citation_audit["orphan_citations"]
    if orphans:
        score -= min(20, 6 + len(orphans) * 4)
        issues.append(
            {
                "severity": "warning",
                "code": "orphan_citations",
                "title": f"{len(orphans)} sitasi yatim (belum masuk Daftar Pustaka)",
                "detail": "Gunakan tombol 'Cari DOI Live' di bawah untuk mencari referensi ilmiah valid dan menyisipkannya ke Daftar Pustaka.",
            }
        )

    uncited = citation_audit["uncited_bibliography"]
    if uncited:
        score -= min(12, 4 + len(uncited) * 2)
        issues.append(
            {
                "severity": "warning",
                "code": "uncited_bibliography",
                "title": f"{len(uncited)} entri Daftar Pustaka belum disitasi di teks",
                "detail": "Pastikan setiap pustaka dikutip pada isi laporan atau hapus pustaka yang tidak digunakan.",
            }
        )

    if citation_audit["entries_missing_doi"]:
        score -= min(8, len(citation_audit["entries_missing_doi"]) * 2)
        issues.append(
            {
                "severity": "info",
                "code": "missing_doi",
                "title": f"{len(citation_audit['entries_missing_doi'])} entri Daftar Pustaka tanpa tautan DOI",
                "detail": "Disarankan menyertakan tautan https://doi.org/... agar sumber dapat diverifikasi.",
            }
        )

    can_autofix_ooxml = bool(
        floating_total > 0 or bad_sections or v_report.leaked_callouts
    )

    return {
        "filename": filename,
        "health_score": max(0, min(100, score)),
        "ooxml_passed": v_report.passed,
        "can_autofix_ooxml": can_autofix_ooxml,
        "floating_total": floating_total,
        "trapped_textbox_snippets": trapped_snippets,
        "ooxml": ooxml_dict,
        "citations": citation_audit,
        "issues": issues,
    }
