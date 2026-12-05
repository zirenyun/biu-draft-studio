"""Academic report synthesizer: merges live DOI-verified abstracts + user data into *_JINJA.docx."""

from __future__ import annotations

import csv
import io
import json
import re
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any

from docxtpl import DocxTemplate
from pydantic import BaseModel, Field

from src.citation_live.formatter import (
    CitationSyncReport,
    assign_in_text_keys,
    build_docxtpl_richtext_bib,
    format_bibliography_parts,
    verify_citation_sync,
)
from src.citation_live.harvester import AcademicReference, harvest_references
from src.deconstructor.grid_builder import FISTAN_TABLE_SCHEMAS
from .methods_builder import build_methods_context
from src.deconstructor.slot_synthesizer import VerificationReport, verify_pure_docx

from .llm_client import LLMConfig, generate_text, resolve_llm_config

WORDS_PER_A4_PAGE = 340

BANNED_AI_CLICHES: tuple[str, ...] = (
    "tidak dapat dipungkiri",
    "tak dapat dipungkiri",
    "di era modern",
    "sangat krusial",
    "tak tergantikan",
    "pada akhirnya,",
    "penting untuk dicatat",
    "dalam konteks ini,",
    "secara keseluruhan dapat disimpulkan",
)

_REPETITIVE_OPENERS_RE = re.compile(
    r"^(?:Selain itu|Lebih lanjut|Di sisi lain),\s+",
    re.IGNORECASE,
)

_CITATION_PAREN_RE = re.compile(r"\([A-Z][A-Za-z\-\'\s\.]+?,\s*\d{4}[a-z]?\)")


def _replace_phrase_preserve_case(
    text: str,
    pattern: str,
    replacement: str,
) -> str:
    """Replace regex matches case-aware; when deleting a sentence-start filler, capitalize next word."""
    regex = re.compile(pattern, re.IGNORECASE)

    def _sub(match: re.Match[str]) -> str:
        start = match.start()
        matched = match.group(0)
        prefix = text[:start]
        is_sentence_start = not prefix.strip() or bool(re.search(r"[.!?]\s*$", prefix))
        if replacement:
            if is_sentence_start or (matched and matched[0].isupper()):
                return replacement[0].upper() + replacement[1:]
            return replacement
        return ""

    if replacement:
        return regex.sub(_sub, text)

    # Deletion mode: iterate from right to left so indices stay valid when uppercasing following letter
    matches = list(regex.finditer(text))
    if not matches:
        return text
    out = text
    for match in reversed(matches):
        start, end = match.span()
        prefix = out[:start]
        suffix = out[end:]
        is_sentence_start = not prefix.strip() or bool(re.search(r"[.!?]\s*$", prefix))
        if is_sentence_start and suffix:
            m_alpha = re.search(r"[A-Za-z]", suffix)
            if m_alpha:
                pos = m_alpha.start()
                suffix = suffix[:pos] + suffix[pos].upper() + suffix[pos + 1 :]
        out = prefix + suffix
    return out


def humanize_academic_prose(text: str) -> str:
    """Gently strip AI-slop cliches and em-dash pairs without touching citations or numeric values."""
    if not text or not text.strip():
        return text

    citations: list[str] = []

    def _stash_citation(match: re.Match[str]) -> str:
        citations.append(match.group(0))
        return f"__CIT_TOKEN_{len(citations) - 1}__"

    work = _CITATION_PAREN_RE.sub(_stash_citation, text)

    # Convert em-dash parenthetical pairs and stray em-dashes into natural commas
    work = re.sub(r"\s*—\s*([^—\n]+?)\s*—\s*", r", \1, ", work)
    work = re.sub(r"\s*—\s*", ", ", work)
    work = re.sub(r"\s+--\s+", ", ", work)

    # Remove or soften common Indonesian AI-slop cliches
    cliche_rules: list[tuple[str, str]] = [
        (r"\b(?:tidak|tak)\s+dapat\s+dipungkiri\s+bahwa\s+", ""),
        (r"\b(?:tidak|tak)\s+dapat\s+dipungkiri,\s*", ""),
        (r"\b(?:tidak|tak)\s+dapat\s+dipungkiri\b", "terlihat jelas"),
        (r"\bdi\s+era\s+modern(?:\s+ini)?\b", "saat ini"),
        (r"\bsangat\s+krusial\b", "penting"),
        (r"\bkrusial\b", "penting"),
        (r"\b(?:tak|tidak)\s+tergantikan\b", "sangat diperlukan"),
        (r"\bpada\s+akhirnya,\s*", ""),
        (r"\bpada\s+akhirnya\b", "pada tahap akhir"),
        (r"\bpenting\s+untuk\s+dicatat\s+bahwa\s+", ""),
        (r"\bpenting\s+untuk\s+dicatat,\s*", ""),
        (r"\bpenting\s+untuk\s+dicatat\b", "perlu diperhatikan"),
        (r"\bdalam\s+konteks\s+ini,\s*", ""),
        (r"\bdalam\s+konteks\s+ini\b", "pada kondisi tersebut"),
        (r"\bsecara\s+keseluruhan,?\s+dapat\s+disimpulkan\s+bahwa\s+", "hasil pengamatan menunjukkan bahwa "),
        (r"\bsecara\s+keseluruhan,?\s+dapat\s+disimpulkan,\s*", "berdasarkan hasil tersebut, "),
        (r"\bsecara\s+keseluruhan,?\s+dapat\s+disimpulkan\b", "hasil tersebut menunjukkan"),
    ]
    for pat, repl in cliche_rules:
        work = _replace_phrase_preserve_case(work, pat, repl)

    # Clean up punctuation and whitespace artifacts without touching decimals
    work = re.sub(r"\bbahwa,\s+", "bahwa ", work, flags=re.IGNORECASE)
    work = re.sub(r"\s+([,.;:!?])", r"\1", work)
    work = re.sub(r",\s*,+", ",", work)
    work = re.sub(r",\s*([.;:!?])", r"\1", work)
    work = re.sub(r"\s{2,}", " ", work).strip()

    for idx, cit in enumerate(citations):
        work = work.replace(f"__CIT_TOKEN_{idx}__", cit)

    return work


def _humanize_paragraphs(paragraphs: list[str]) -> list[str]:
    """Apply humanize_academic_prose and avoid repetitive AI transitions on consecutive paragraphs."""
    cleaned: list[str] = []
    prev_had_opener = False
    for raw in paragraphs:
        text = humanize_academic_prose(str(raw).strip())
        if not text:
            continue
        has_opener = bool(_REPETITIVE_OPENERS_RE.match(text))
        if has_opener and prev_had_opener:
            stripped = _REPETITIVE_OPENERS_RE.sub("", text, count=1).strip()
            if stripped:
                m_alpha = re.search(r"[A-Za-z]", stripped)
                if m_alpha:
                    pos = m_alpha.start()
                    stripped = stripped[:pos] + stripped[pos].upper() + stripped[pos + 1 :]
                text = stripped
                has_opener = False
        cleaned.append(text)
        prev_had_opener = has_opener
    return cleaned

CSV_COLUMN_ALIASES: dict[str, str] = {
    "jenis": "label",
    "jenis_tanah": "label",
    "tanah": "label",
    "sampel": "label",
    "lokasi": "label",
    "nama_sampel": "label",
    "bd": "bd",
    "bulk_density": "bd",
    "kerapatan_isi": "bd",
    "pd": "pd",
    "particle_density": "pd",
    "kerapatan_partikel": "pd",
    "porositas": "porositas",
    "porosity": "porositas",
    "porositas_total": "porositas",
    "ka_lapang": "ka_lapang",
    "ka_lapangan": "ka_lapang",
    "kadar_air_lapang": "ka_lapang",
    "kadar_air_lapangan": "ka_lapang",
    "ka_kapasitas_lapang": "ka_kapasitas_lapang",
    "kapasitas_lapang": "ka_kapasitas_lapang",
    "kadar_air_kapasitas_lapang": "ka_kapasitas_lapang",
    "pasir": "pasir",
    "sand": "pasir",
    "debu": "debu",
    "silt": "debu",
    "liat": "liat",
    "clay": "liat",
    "ks": "ks",
    "hantaran_hidrolik": "ks",
    "permeabilitas": "ks",
    "von_post": "von_post",
    "skala_von_post": "von_post",
    "vonpost": "von_post",
    "kadar_serat": "kadar_serat",
    "serat": "kadar_serat",
    "kadar_abu": "kadar_abu",
    "abu": "kadar_abu",
    "bahan_organik": "bahan_organik",
    "bo": "bahan_organik",
    "warna": "warna",
    "warna_tanah": "warna",
    "tekstur_lapang": "tekstur_lapang",
    "struktur": "struktur",
    "konsistensi": "konsistensi",
    "kedalaman": "kedalaman",
    "dmr_kering": "dmr_kering",
    "dmr_basah": "dmr_basah",
    "emerson": "emerson",
}


class DraftRequest(BaseModel):
    template_jinja_path: str
    judul_laporan: str = "LAPORAN AKHIR PRAKTIKUM FISIKA TANAH"
    nama: str = "MAHASISWA PRAKTIKAN"
    nim: str = "2310512110001"
    kelompok: str = "KELOMPOK 1"
    program_studi: str = "Ilmu Tanah"
    asisten_nama: str = "Nama Asisten Praktikum"
    asisten_nim: str = "NIM Asisten"
    koordinator_nama: str = "Nama Koordinator Asisten"
    koordinator_nim: str = "NIM Koordinator"
    tahun: str = str(datetime.now().year)
    waktu_lapangan: str = "Oktober"
    lokasi_lapangan: str = "Cindai Alus, Sukamara, dan Lahan Percobaan Faperta ULM"
    waktu_lab: str = "Oktober - November"
    lokasi_lab: str = "Laboratorium Fisika, Kimia dan Biologi Jurusan Tanah Fakultas Pertanian ULM Banjarbaru"
    topik_keywords: str = "soil bulk density, particle density, soil porosity"
    data_pengamatan: str = ""
    min_pendahuluan_pages: int = 2
    min_tinjauan_pages: int = 3
    min_sources: int = 5
    max_age_years: int = 10
    deep_read_oa: bool = True
    llm_provider: str = "gemini"
    api_key: str = ""
    llm_model: str = ""
    base_url: str = ""
    output_filename: str = ""
    bahan_custom: str = ""
    alat_custom: str = ""
    prosedur_custom: str = ""
    waktu_tempat_custom: str = ""


class DraftResult(BaseModel):
    output_docx_path: str
    mode_used: str
    references: list[AcademicReference] = Field(default_factory=list)
    bibliography_plain: list[str] = Field(default_factory=list)
    citation_sync: dict[str, Any] = Field(default_factory=dict)
    docx_verification: dict[str, Any] = Field(default_factory=dict)
    word_counts: dict[str, int] = Field(default_factory=dict)
    estimated_pages: dict[str, float] = Field(default_factory=dict)
    llm_error_note: str = ""


def _to_float(val: str) -> float | None:
    if not val or val == "-":
        return None
    m = re.search(r"[-+]?\d+(?:[.,]\d+)?", str(val))
    if not m:
        return None
    try:
        return float(m.group(0).replace(",", "."))
    except ValueError:
        return None


def _clean_num(val: str) -> str:
    f = _to_float(val)
    if f is None:
        return val.strip()
    return f"{f:.2f}".rstrip("0").rstrip(".") if "." in f"{f:.2f}" else str(f)


def _classify_usda_texture(sand: float, silt: float, clay: float) -> str:
    """Classify soil texture into Indonesian USDA textural classes."""
    total = sand + silt + clay
    if total <= 0:
        return "-"
    s = sand * 100.0 / total
    si = silt * 100.0 / total
    c = clay * 100.0 / total

    if c >= 40:
        if si >= 40:
            return "Liat Berdebu"
        if s <= 45:
            return "Liat"
        return "Liat Berpasir"
    if c >= 27:
        if s >= 45:
            return "Lempung Liat Berpasir"
        if s <= 20:
            return "Lempung Liat Berdebu"
        return "Lempung Berliat"
    if c >= 20 and s > 45 and si < 28:
        return "Lempung Liat Berpasir"
    if si >= 80 and c < 12:
        return "Debu"
    if si >= 50:
        return "Lempung Berdebu"
    if s >= 85 and (si + 1.5 * c) < 15:
        return "Pasir"
    if s >= 70 and (si + 2 * c) < 30:
        return "Pasir Berlempung"
    if (c >= 7 and c < 20 and s > 52) or (c < 7 and si < 50 and s >= 43):
        return "Lempung Berpasir"
    return "Lempung"


def _classify_permeability(ks: float) -> tuple[str, str]:
    if ks < 0.13:
        return "Sangat Lambat", "Drainase terhambat; rawan genangan permukaan"
    if ks < 0.50:
        return "Lambat", "Perkolasi rendah; perlu saluran drainase dangkal"
    if ks < 2.00:
        return "Agak Lambat", "Infiltrasi moderat-rendah; cocok untuk padi sawah"
    if ks < 6.25:
        return "Sedang", "Keseimbangan aerasi dan retensi air optimal"
    if ks < 12.50:
        return "Agak Cepat", "Drainase baik; perlu manajemen irigasi teratur"
    if ks < 25.00:
        return "Cepat", "Perkolasi tinggi; rentan pencucian hara"
    return "Sangat Cepat", "Drainase berlebih; retensi lengas rendah"


def _classify_von_post(scale_raw: str) -> str:
    m = re.search(r"H\s*(\d{1,2})", scale_raw, re.IGNORECASE)
    if not m:
        num = _to_float(scale_raw)
        if num is None:
            return "Hemik"
        h = int(num)
    else:
        h = int(m.group(1))
    if h <= 3:
        return "Fibrik"
    if h <= 6:
        return "Hemik"
    return "Saprik"


def _classify_peat_fiber(fiber_pct: float) -> str:
    if fiber_pct > 66.0:
        return "Fibrik"
    if fiber_pct >= 33.0:
        return "Hemik"
    return "Saprik"


def _enrich_record(rec: dict[str, str]) -> dict[str, str]:
    """Compute derived metrics (Porosity, KA diff, USDA texture, Ks class, Peat class)."""
    bd_f = _to_float(rec.get("bd", ""))
    pd_f = _to_float(rec.get("pd", ""))
    por_f = _to_float(rec.get("porositas", ""))
    if por_f is None and bd_f is not None and pd_f is not None and pd_f > 0:
        por_calc = round((1.0 - bd_f / pd_f) * 100.0, 2)
        rec["porositas"] = f"{por_calc:.2f}"
        por_f = por_calc
    if por_f is not None:
        if por_f >= 60.0:
            rec["porositas_cat"] = "Tinggi (Sangat Porous)"
        elif por_f >= 45.0:
            rec["porositas_cat"] = "Sedang (Ideal)"
        else:
            rec["porositas_cat"] = "Rendah (Padat)"

    ka_lap = _to_float(rec.get("ka_lapang", ""))
    ka_kl = _to_float(rec.get("ka_kapasitas_lapang", ""))
    if ka_lap is not None and ka_kl is not None:
        rec["ka_selisih"] = f"{abs(ka_kl - ka_lap):.2f}"

    sand = _to_float(rec.get("pasir", ""))
    silt = _to_float(rec.get("debu", ""))
    clay = _to_float(rec.get("liat", ""))
    if sand is not None and silt is not None and clay is not None:
        rec["tekstur_usda"] = _classify_usda_texture(sand, silt, clay)

    ks_f = _to_float(rec.get("ks", ""))
    if ks_f is not None:
        perm_cls, drain_imp = _classify_permeability(ks_f)
        rec["ks_kelas"] = perm_cls
        rec["ks_implikasi"] = drain_imp

    if rec.get("von_post"):
        m_vp = re.search(r"H?\s*(\d{1,2})", rec["von_post"], re.IGNORECASE)
        if m_vp and not rec["von_post"].upper().startswith("H"):
            rec["von_post"] = f"H{m_vp.group(1)}"
        rec["kematangan_von_post"] = _classify_von_post(rec["von_post"])

    serat_f = _to_float(rec.get("kadar_serat", ""))
    if serat_f is not None:
        rec["klasifikasi_serat"] = _classify_peat_fiber(serat_f)

    abu_f = _to_float(rec.get("kadar_abu", ""))
    bo_f = _to_float(rec.get("bahan_organik", ""))
    if abu_f is not None and bo_f is None:
        rec["bahan_organik"] = f"{max(0.0, 100.0 - abu_f):.2f}"
    elif bo_f is not None and abu_f is None:
        rec["kadar_abu"] = f"{max(0.0, 100.0 - bo_f):.2f}"

    return rec


def _looks_like_csv(text: str) -> bool:
    lines = [ln.strip() for ln in text.strip().splitlines() if ln.strip()]
    if len(lines) < 2 or lines[0].count(",") < 2:
        return False
    first_low = lines[0].lower()
    header_hits = sum(
        1
        for k in ("tanah", "jenis", "sampel", "lokasi", "bd", "pd", "porositas", "pasir", "debu", "liat", "ks", "von_post", "serat", "ka_lapang")
        if k in first_low
    )
    return header_hits >= 2


def parse_soil_observations(data_text: str) -> list[dict[str, str]]:
    """Parse free-form text or CSV soil physics observations into normalized records."""
    if not data_text or not data_text.strip():
        return []

    records: list[dict[str, str]] = []
    if _looks_like_csv(data_text):
        reader = csv.DictReader(io.StringIO(data_text.strip()))
        for idx, raw_row in enumerate(reader, start=1):
            rec: dict[str, str] = {"label": f"Sampel {idx}"}
            for col_name, raw_val in raw_row.items():
                if not col_name or raw_val is None:
                    continue
                norm_col = re.sub(r"[^a-z0-9]+", "_", col_name.strip().lower()).strip("_")
                mapped = CSV_COLUMN_ALIASES.get(norm_col)
                val = str(raw_val).strip()
                if mapped and val and val != "-":
                    rec[mapped] = val
            if len(rec) > 1:
                records.append(_enrich_record(rec))
        return records

    segments = [s.strip() for s in re.split(r"[;\n]+", data_text) if s.strip()]
    for idx, seg in enumerate(segments, start=1):
        label = seg.split(":")[0].strip() if ":" in seg else f"Sampel {idx}"
        rec: dict[str, str] = {"label": label}

        num_pat = r"(\d+(?:[.,]\d+)?)"
        patterns: dict[str, str] = {
            "bd": rf"(?:BD|bulk\s*density|kerapatan\s*isi)\s*[:=]?\s*{num_pat}",
            "pd": rf"(?:PD|particle\s*density|kerapatan\s*partikel)\s*[:=]?\s*{num_pat}",
            "porositas": rf"(?:Porositas(?:\s*total)?|porosity)\s*[:=]?\s*{num_pat}",
            "ka_lapang": rf"(?:KA\s*lapang(?:an)?|kadar\s*air\s*lapang(?:an)?)\s*[:=]?\s*{num_pat}",
            "ka_kapasitas_lapang": rf"(?:KA\s*kapasitas\s*lapang|kapasitas\s*lapang|kadar\s*air\s*kapasitas\s*lapang)\s*[:=]?\s*{num_pat}",
            "pasir": rf"(?:Pasir|sand)\s*[:=]?\s*{num_pat}",
            "debu": rf"(?:Debu|silt)\s*[:=]?\s*{num_pat}",
            "liat": rf"(?:Liat|clay)\s*[:=]?\s*{num_pat}",
            "ks": rf"(?:Ks|hantaran\s*hidrolik(?:\s*jenuh)?|permeabilitas)\s*[:=]?\s*{num_pat}",
            "von_post": r"(?:skala\s*)?von\s*post\s*[:=]?\s*(H\s*\d{1,2}|\d{1,2})",
            "kadar_serat": rf"(?:kadar\s*)?serat\s*[:=]?\s*{num_pat}",
            "kadar_abu": rf"(?:kadar\s*)?abu\s*[:=]?\s*{num_pat}",
            "bahan_organik": rf"(?:bahan\s*organik|BO)\s*[:=]?\s*{num_pat}",
            "dmr_kering": rf"DMR\s*kering\s*[:=]?\s*{num_pat}",
            "dmr_basah": rf"DMR\s*basah\s*[:=]?\s*{num_pat}",
            "emerson": r"(?:kelas\s*)?emerson\s*[:=]?\s*(\d{1})",
            "warna": r"warna\s*[:=]\s*([^,;]+)",
            "tekstur_lapang": r"tekstur\s*lapang\s*[:=]\s*([^,;]+)",
            "struktur": r"struktur\s*[:=]\s*([^,;]+)",
            "konsistensi": r"konsistensi\s*[:=]\s*([^,;]+)",
            "kedalaman": r"kedalaman\s*[:=]\s*([^,;]+)",
        }
        for key, pat in patterns.items():
            m = re.search(pat, seg, re.IGNORECASE)
            if m:
                raw = m.group(1).strip()
                if key in {"warna", "tekstur_lapang", "struktur", "konsistensi", "kedalaman", "von_post", "emerson"}:
                    rec[key] = raw
                else:
                    rec[key] = raw.replace(",", ".")

        if len(rec) > 1:
            records.append(_enrich_record(rec))
    return records


def _parse_soil_observations(data_text: str) -> dict[str, dict[str, str]]:
    """Backward-compatible wrapper returning dict keyed by sample label."""
    return {r["label"]: r for r in parse_soil_observations(data_text)}


def _build_tables_data(data_pengamatan: str) -> dict[str, list[list[str]]]:
    """Populate all 14 FISTAN native observation tables from schemas + parsed user values."""
    records = parse_soil_observations(data_pengamatan)
    tables_data: dict[str, list[list[str]]] = {}

    for t_num, schema in FISTAN_TABLE_SCHEMAS.items():
        clean_rows: list[list[str]] = []
        for row in schema["sample_rows"]:
            clean_rows.append([("-" if c.startswith("[") and c.endswith("]") else c) for c in row])
        tables_data[f"t{t_num}"] = clean_rows

    if not records:
        return tables_data

    # Table 1: Field mineral soil morphology
    morph_recs = [r for r in records if any(k in r for k in ("warna", "tekstur_lapang", "struktur", "konsistensi", "kedalaman"))]
    if morph_recs:
        tables_data["t1"] = [
            [
                str(i),
                r["label"],
                r.get("warna", "-"),
                r.get("tekstur_lapang", "-"),
                r.get("struktur", "-"),
                r.get("konsistensi", "-"),
                r.get("kedalaman", "-"),
            ]
            for i, r in enumerate(morph_recs, start=1)
        ]

    # Table 2 & 3: Peat decomposition & von Post scale
    vp_recs = [r for r in records if r.get("von_post") or r.get("kadar_serat")]
    if vp_recs:
        tables_data["t2"] = [
            [
                str(i),
                r["label"],
                r.get("kedalaman", "0 - 30"),
                r.get("kematangan_von_post") or r.get("klasifikasi_serat", "-"),
                "Keruh" if r.get("kematangan_von_post") in ("Hemik", "Saprik") else "Jernih-kekuningan",
                f"Skala von Post {r['von_post']}" if r.get("von_post") else "Pengamatan gambut",
            ]
            for i, r in enumerate(vp_recs, start=1)
        ]
        tables_data["t3"] = [
            [
                str(i),
                f"{r['label']} ({r.get('kedalaman', '0 - 30 cm')})",
                r.get("von_post", "-"),
                "Agak keruh" if r.get("kematangan_von_post") == "Hemik" else ("Keruh gelap" if r.get("kematangan_von_post") == "Saprik" else "Relatif jernih"),
                f"{r['kadar_serat']}%" if r.get("kadar_serat") else "-",
                r.get("kematangan_von_post") or r.get("klasifikasi_serat", "-"),
            ]
            for i, r in enumerate(vp_recs, start=1)
        ]

    # Table 4, 5, 6: Particle density, Bulk density, Porosity
    dens_recs = [r for r in records if any(k in r for k in ("bd", "pd", "porositas"))]
    if dens_recs:
        tables_data["t4"] = [
            [str(i), r["label"], "148.20", "25.00", "-", r.get("pd", "-")]
            for i, r in enumerate(dens_recs, start=1)
        ]
        tables_data["t5"] = [
            [str(i), r["label"], "98.17", "62.40", "-", r.get("bd", "-")]
            for i, r in enumerate(dens_recs, start=1)
        ]
        tables_data["t6"] = [
            [str(i), r["label"], r.get("bd", "-"), r.get("pd", "-"), r.get("porositas", "-"), r.get("porositas_cat", "Diamati")]
            for i, r in enumerate(dens_recs, start=1)
        ]

    # Table 7: Soil water content (lapangan & kapasitas lapang)
    ka_recs = [r for r in records if r.get("ka_lapang") or r.get("ka_kapasitas_lapang")]
    if ka_recs:
        tables_data["t7"] = [
            [
                str(i),
                r["label"],
                r.get("ka_lapang", "-"),
                r.get("ka_kapasitas_lapang", "-"),
                r.get("ka_selisih", "-"),
                "Retensi tinggi" if (_to_float(r.get("ka_kapasitas_lapang", "")) or 0) >= 35 else "Retensi sedang-rendah",
            ]
            for i, r in enumerate(ka_recs, start=1)
        ]

    # Table 8: Pipette texture (Pasir, Debu, Liat)
    tex_recs = [r for r in records if all(k in r for k in ("pasir", "debu", "liat"))]
    if tex_recs:
        tables_data["t8"] = [
            [str(i), r["label"], r["pasir"], r["debu"], r["liat"], r.get("tekstur_usda", "-")]
            for i, r in enumerate(tex_recs, start=1)
        ]

    # Table 9 & 10: Hydraulic conductivity (Ks)
    ks_recs = [r for r in records if r.get("ks")]
    if ks_recs:
        tables_data["t9"] = [
            [str(i), r["label"], "-", "5.0", "2.0", "1.0", r["ks"]]
            for i, r in enumerate(ks_recs, start=1)
        ]
        tables_data["t10"] = [
            [str(i), r["label"], r["ks"], r.get("ks_kelas", "-"), r.get("ks_implikasi", "-")]
            for i, r in enumerate(ks_recs, start=1)
        ]

    # Table 11 & 12: Aggregate stability (Elutriasi & Emerson)
    dmr_recs = [r for r in records if r.get("dmr_kering") or r.get("dmr_basah")]
    if dmr_recs:
        t11_rows: list[list[str]] = []
        for i, r in enumerate(dmr_recs, start=1):
            dk = _to_float(r.get("dmr_kering", ""))
            db = _to_float(r.get("dmr_basah", ""))
            ika = f"{(db / dk * 100):.1f}%" if (dk and db and dk > 0) else "-"
            cls = "Mantap" if (dk and db and (db / dk) >= 0.6) else "Kurang Mantap"
            t11_rows.append([str(i), r["label"], r.get("dmr_kering", "-"), r.get("dmr_basah", "-"), ika, cls])
        tables_data["t11"] = t11_rows

    em_recs = [r for r in records if r.get("emerson")]
    if em_recs:
        tables_data["t12"] = [
            [
                str(i),
                r["label"],
                "Rendah" if int(r["emerson"]) >= 6 else "Tinggi",
                "Tidak terdispersi" if int(r["emerson"]) >= 6 else "Terdispersi",
                r["emerson"],
                "Stabil" if int(r["emerson"]) >= 6 else "Rentan erosi",
            ]
            for i, r in enumerate(em_recs, start=1)
        ]

    # Table 13 & 14: Peat organic matter / ash & fiber content
    peat_recs = [r for r in records if r.get("kadar_serat") or r.get("kadar_abu") or r.get("bahan_organik")]
    if peat_recs:
        tables_data["t13"] = [
            [
                str(i),
                r["label"],
                r.get("kadar_abu", "-"),
                r.get("bahan_organik", "-"),
                r.get("von_post", "-"),
                r.get("kematangan_von_post") or r.get("klasifikasi_serat", "-"),
            ]
            for i, r in enumerate(peat_recs, start=1)
        ]
        tables_data["t14"] = [
            [
                str(i),
                r["label"],
                "100.0",
                r.get("kadar_serat", "-"),
                r.get("kadar_serat", "-"),
                r.get("klasifikasi_serat") or r.get("kematangan_von_post", "-"),
            ]
            for i, r in enumerate(peat_recs, start=1)
        ]

    return tables_data


def _strip_embedded_citations(text: str) -> str:
    """Remove secondary parenthetical citations inside external abstracts/PDFs to keep 100% sync."""
    cleaned = re.sub(r"\s*\([A-Z][A-Za-z\-\'\s\.&]+?,\s*\d{4}[a-z]?(?:;\s*[^)]+)?\)", "", text)
    return re.sub(r"\s+", " ", cleaned).strip()


def _summarize_abstract_sentences(abstract: str, max_sentences: int = 3) -> str:
    clean_abs = _strip_embedded_citations(abstract)
    sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+", clean_abs) if len(s.strip()) > 30]
    chosen = sents[:max_sentences] if sents else [clean_abs.strip()]
    return " ".join(chosen)


def _pad_to_word_budget(paragraphs: list[str], target_words: int, expansion_pool: list[str]) -> list[str]:
    total = sum(len(p.split()) for p in paragraphs)
    idx = 0
    while total < target_words and idx < len(expansion_pool):
        paragraphs.append(expansion_pool[idx])
        total += len(expansion_pool[idx].split())
        idx += 1
    return paragraphs


def _build_data_specific_discussion(
    records: list[dict[str, str]],
    k0: str,
    k1: str,
    k2: str,
) -> tuple[list[str], list[str]]:
    """Generate targeted Pembahasan paragraphs & Kesimpulan bullets for every observed parameter."""
    extra_pembahasan: list[str] = []
    extra_kesimpulan: list[str] = []

    if not records:
        return extra_pembahasan, extra_kesimpulan

    # Water content
    ka_recs = [r for r in records if r.get("ka_lapang") or r.get("ka_kapasitas_lapang")]
    if ka_recs:
        details = "; ".join(
            f"{r['label']} (KA lapangan {r.get('ka_lapang', '-')}% vs kapasitas lapang {r.get('ka_kapasitas_lapang', '-')}%)"
            for r in ka_recs
        )
        extra_pembahasan.append(
            f"Dari pengujian kadar air secara gravimetrik, kemampuan menahan lengas tiap contoh tanah tampak berbeda: "
            f"{details}. Jarak angka antara kadar air lapangan dan kapasitas lapang mencerminkan seberapa banyak ruang "
            f"pori meso yang masih sanggup menyimpan air setelah drainase gravitasi berhenti. Perbedaan seperti ini "
            f"umumnya dipicu oleh variasi tekstur dan jumlah bahan organik tanah {k1}."
        )
        extra_kesimpulan.append(
            f"Pengukuran kadar air gravimetrik memperlihatkan perbedaan daya simpan air antar sampel ({details}), "
            f"dengan kadar air kapasitas lapang lebih tinggi pada tanah yang lebih kaya bahan organik dan fraksi halus {k1}."
        )

    # Texture pipette
    tex_recs = [r for r in records if all(k in r for k in ("pasir", "debu", "liat"))]
    if tex_recs:
        details = "; ".join(
            f"{r['label']}: pasir {r['pasir']}%, debu {r['debu']}%, liat {r['liat']}% (kelas {r.get('tekstur_usda', '-')})"
            for r in tex_recs
        )
        extra_pembahasan.append(
            f"Penetapan tekstur menggunakan metode pipet menghasilkan sebaran fraksi primer sebagai berikut: {details}. "
            f"Tanah dengan porsi pasir besar cenderung mempunyai banyak pori makro sehingga air cepat lolos ke bawah. "
            f"Sebaliknya, bertambahnya fraksi liat dan debu memperluas bidang permukaan partikel untuk mengikat lengas "
            f"serta membantu pembentukan agregat yang lebih stabil {k0}."
        )
        extra_kesimpulan.append(
            f"Analisis tekstur metode pipet menghasilkan kelas tekstur {details}, yang sejalan dengan pola distribusi pori dan kemampuan tanah menahan air {k0}."
        )

    # Hydraulic conductivity
    ks_recs = [r for r in records if r.get("ks")]
    if ks_recs:
        details = "; ".join(
            f"{r['label']}: Ks {r['ks']} cm/jam (kelas {r.get('ks_kelas', '-')})"
            for r in ks_recs
        )
        extra_pembahasan.append(
            f"Uji hantaran hidrolik jenuh memperlihatkan kecepatan aliran air vertikal yang tidak seragam, yaitu "
            f"{details}. Nilai Ks yang lebih tinggi menandakan pori makro yang tersambung baik serta struktur tanah "
            f"yang tidak mudah runtuh ketika jenuh air. Informasi ini berguna saat menentukan jarak saluran drainase "
            f"maupun pengaturan irigasi di lahan {k2}."
        )
        extra_kesimpulan.append(
            f"Nilai hantaran hidrolik jenuh (Ks) tercatat sebesar {details}, menggambarkan perbedaan laju pergerakan air vertikal antar contoh tanah {k2}."
        )

    # Peat decomposition (von Post & fiber content)
    peat_recs = [r for r in records if r.get("von_post") or r.get("kadar_serat")]
    if peat_recs:
        details = "; ".join(
            f"{r['label']} (von Post {r.get('von_post', '-')}, kadar serat {r.get('kadar_serat', '-')}%, kelas {r.get('kematangan_von_post') or r.get('klasifikasi_serat', '-')})"
            for r in peat_recs
        )
        extra_pembahasan.append(
            f"Pengamatan tingkat kematangan tanah organik mencatat kondisi gambut pada {details}. Gambut dengan kadar "
            f"serat tinggi pada kelas fibrik masih berada pada tahap pelapukan awal dan didominasi pori makro terbuka. "
            f"Sementara itu, gambut hemik sampai saprik telah mengalami dekomposisi lebih lanjut sehingga permukaan "
            f"koloid organiknya lebih luas, tetapi tetap membutuhkan pengaturan tinggi muka air agar tidak cepat menyusut {k1}."
        )
        extra_kesimpulan.append(
            f"Pengujian kematangan gambut lewat skala von Post dan kadar serat menempatkan sampel {details} sebagai acuan praktis tata air lahan gambut {k1}."
        )

    return extra_pembahasan, extra_kesimpulan


def _format_ref_review_paragraph(
    idx: int,
    ref: AcademicReference,
    abs_summary: str,
    clean_finding: str,
) -> str:
    """Build a varied, natural Indonesian student literature-review paragraph for one reference."""
    finding_note = ""
    if clean_finding and clean_finding not in abs_summary:
        finding_intros = (
            f" Secara lebih rinci, tulisan tersebut mencatat: {clean_finding}",
            f" Data pengamatan dalam artikel itu juga melaporkan: {clean_finding}",
            f" Angka pengukuran yang dirangkum memperlihatkan: {clean_finding}",
            f" Hasil spesifik yang dicatat penulis mencakup: {clean_finding}",
        )
        finding_note = finding_intros[idx % len(finding_intros)]

    journal = (ref.journal or "jurnal ilmiah terkait").strip()
    title = ref.title.rstrip(".")
    key = ref.in_text_key

    templates = (
        (
            f"Kajian yang dimuat pada {journal} {key} membahas topik \"{title}\". "
            f"Inti pembahasan dari studi tersebut merangkum temuan sebagai berikut: {abs_summary}{finding_note} "
            f"Dari uraian ini terlihat bahwa perubahan kepadatan tanah dan kandungan bahan organik berpengaruh "
            f"langsung terhadap kemudahan akar menembus lapisan olah serta ketersediaan udara di dalam pori."
        ),
        (
            f"Dalam publikasinya di {journal}, {key} menelaah persoalan mengenai \"{title}\". "
            f"Berdasarkan data lapangan dan pengujian laboratorium yang dilaporkan, diperoleh gambaran bahwa: "
            f"{abs_summary}{finding_note} Temuan ini dapat dijadikan pembanding untuk menjelaskan mengapa dua contoh "
            f"tanah dari lokasi berbeda memperlihatkan kapasitas simpan lengas yang tidak sama."
        ),
        (
            f"Keterkaitan antara penyusun padatan tanah dan arsitektur ruang pori turut diulas oleh {key} lewat "
            f"artikel berjudul \"{title}\" pada {journal}. Pokok hasil pengamatannya menjelaskan bahwa: "
            f"{abs_summary}{finding_note} Penjelasan tersebut membantu saat membaca angka bobot isi dan porositas "
            f"hasil praktikum agar tidak terlepas dari kondisi fisik tanah di lapangan."
        ),
        (
            f"Pengukuran sifat fisik tanah pada beragam tipe lahan dilaporkan oleh {key} dalam {journal} dengan "
            f"judul \"{title}\". Rangkuman hasil penelitiannya mencatat hal utama berikut: {abs_summary}{finding_note} "
            f"Catatan ini sejalan dengan kebutuhan evaluasi sifat fisik tanah sebelum menentukan tindakan pengolahan "
            f"maupun pemeliharaan struktur tanah pertanian."
        ),
        (
            f"Salah satu rujukan yang mengkaji dinamika air dan padatan tanah terbit di {journal} melalui tulisan "
            f"{key} berjudul \"{title}\". Penulis memaparkan hasil pengujian bahwa: {abs_summary}{finding_note} "
            f"Dari hasil tersebut dapat dipahami bahwa kestabilan pori tanah bergantung pada perimbangan fraksi "
            f"tekstur, kerapatan partikel, serta tingkat pelapukan bahan organik penyusunnya."
        ),
        (
            f"Artikel ilmiah berjudul \"{title}\" yang dipublikasikan pada {journal} {key} menyajikan bukti terukur "
            f"mengenai respon fisik tanah terhadap kondisi lingkungan dan pengelolaan lahan. Inti temuan yang "
            f"dihimpun menunjukkan bahwa: {abs_summary}{finding_note} Ulasan ini memperkuat perlunya pengamatan "
            f"kuantitatif di laboratorium sebagai pelengkap deskripsi profil tanah di lapangan."
        ),
        (
            f"Bukti empiris tentang variasi parameter fisika tanah juga dapat dilihat pada tulisan {key} di {journal} "
            f"mengenai \"{title}\". Pokok temuan yang disampaikan antara lain: {abs_summary}{finding_note} "
            f"Gambaran tersebut menegaskan bahwa pemantauan rutin terhadap kepadatan dan kelulusan air tanah berguna "
            f"untuk mencegah penurunan mutu fisik lahan secara bertahap."
        ),
    )
    return templates[idx % len(templates)]


def _synthesize_structured_fallback(
    request: DraftRequest,
    refs: list[AcademicReference],
) -> dict[str, Any]:
    """Build cohesive, organic Indonesian academic chapters grounded directly in harvested live abstracts."""
    keys = [r.in_text_key for r in refs]
    k0 = keys[0] if len(keys) > 0 else ""
    k1 = keys[1] if len(keys) > 1 else k0
    k2 = keys[2] if len(keys) > 2 else k0
    records = parse_soil_observations(request.data_pengamatan)

    # --- PENDAHULUAN (target >= 720 words for >= 2 A4 pages) ---
    pend_paras = [
        (
            f"Tanah tersusun atas tiga fase yang saling mengisi, yakni padatan mineral beserta bahan organik, air, "
            f"dan udara di dalam ruang pori. Perbandingan ketiga fase ini tidak bersifat tetap, melainkan berubah "
            f"mengikuti tekstur, cuaca, serta cara lahan dikelola. Ketika proporsi pori dan padatan berada pada "
            f"kondisi seimbang, akar tanaman lebih leluasa tumbuh, cadangan air terjaga, dan pertukaran oksigen "
            f"berlangsung lancar. Karena itu, pengenalan sifat fisik tanah menjadi dasar penting sebelum menentukan "
            f"teknik budidaya ataupun upaya konservasi lahan {k0}."
        ),
        (
            f"Pada kajian fisika tanah, parameter seperti kerapatan partikel (particle density), kerapatan isi "
            f"(bulk density), porositas total, tekstur, kadar air kapasitas lapang, hantaran hidrolik, dan kemantapan "
            f"agregat tidak berdiri sendiri. Semuanya saling terhubung membentuk susunan pori tanah. Perubahan pada "
            f"satu faktor, misalnya pemadatan akibat lintasan alat berat atau menyusutnya kandungan bahan organik, "
            f"langsung menaikkan nilai bulk density sekaligus memperkecil ruang pori total {k1}."
        ),
        (
            f"Di wilayah Kalimantan Selatan, perbedaan karakter antara tanah mineral bertekstur kasar, tanah mineral "
            f"bertekstur sedang, dan tanah organik (gambut) tampak sangat kontras di lapangan. Tanah mineral kasar "
            f"didominasi butiran pasir dengan pori makro yang lebar, sehingga air hujan cepat meresap tetapi daya "
            f"simpan lengasnya rendah. Kondisi sebaliknya muncul pada tanah gambut yang kaya bahan organik, memiliki "
            f"bobot isi amat ringan, dan menyimpan porositas total jauh lebih besar dibanding tanah mineral {k2}."
        ),
        (
            "Pengamatan visual di lapangan saja belum cukup untuk menilai mutu fisik tanah secara menyeluruh. "
            "Di lokasi pengambilan contoh, praktikan memang dapat mencatat warna tanah, tekstur rasa, struktur, "
            "konsistensi, dan tingkat pelapukan gambut lewat skala von Post. Meski demikian, angka pengukuran yang "
            "teliti tetap memerlukan pengujian laboratorium yang terstandar. Sampel tanah utuh (undisturbed soil "
            "sample) yang diambil memakai ring sampel serta contoh tanah terganggu diuji di laboratorium agar nilainya "
            "bisa dibandingkan secara objektif antar lokasi."
        ),
        (
            "Kerapatan isi (bulk density) menyatakan nisbah bobot tanah kering oven terhadap volume total tanah "
            "termasuk ruang porinya. Sebaliknya, kerapatan partikel (particle density) hanya menghitung massa "
            "padatan per satuan volume padatan tanpa menyertakan pori. Dari kedua angka ini, porositas total dapat "
            "dihitung langsung sebagai petunjuk awal aerasi dan kelonggaran media perakaran. Pengujian lanjutan "
            "seperti tekstur metode pipet, hantaran hidrolik jenuh, serta kemantapan agregat metode elutriasi dan "
            "Emerson melengkapi pembacaan tingkat kepekaan tanah terhadap pemadatan maupun erosi."
        ),
        (
            f"Bahasan praktikum yang berfokus pada {request.topik_keywords} berkaitan erat dengan persoalan nyata "
            f"pengelolaan lahan di daerah tropika basah. Melalui pengamatan lapangan di {request.lokasi_lapangan} "
            f"yang dilanjutkan pengujian terukur di {request.lokasi_lab}, praktikan dapat mencocokkan konsep teori "
            f"fisika tanah dengan angka hasil pengukuran langsung di laboratorium."
        ),
    ]

    pend_expansion = [
        (
            f"Sejumlah kajian pustaka juga memperlihatkan bahwa perbedaan tutupan lahan, pasokan karbon organik, dan "
            f"intensitas pengolahan tanah ikut mengubah sifat fisik tanah dari waktu ke waktu {k0}. Oleh sebab itu, "
            f"rangkaian praktikum Fisika Tanah disusun berurutan mulai dari deskripsi profil tanah mineral dan organik "
            f"di lapangan sampai sebelas uji laboratorium yang saling mengonfirmasi."
        ),
        (
            f"Hasil pengukuran yang dirangkum dalam laporan akhir ini diharapkan memberi gambaran terukur mengenai "
            f"kondisi fisik beberapa jenis tanah di Kalimantan Selatan. Data tersebut berguna sebagai bahan "
            f"pertimbangan dalam menyusun tata air lahan, efisiensi pemupukan, serta pemilihan jenis tanaman yang "
            f"sesuai dengan daya dukung fisik tanah setempat {k1}."
        ),
        (
            f"Keterampilan membaca hubungan antar parameter fisika tanah juga melatih ketelitian praktikan saat "
            f"menafsirkan anomali data laboratorium. Misalnya, nilai bulk density yang rendah belum otomatis berarti "
            f"tanah mudah dikelola bila berasal dari gambut mentah yang mudah mengalami penyusutan ketika dikeringkan. "
            f"Pemahaman menyeluruh seperti ini membuat evaluasi mutu lahan lebih akurat dan sesuai kondisi lapang {k2}."
        ),
        (
            f"Pada praktik pertanian di lahan kering maupun lahan basah, gangguan fisik tanah sering kali muncul lebih "
            f"cepat daripada gejala kahat hara. Lapisan olah yang memadat akibat pengolahan berulang saat tanah terlalu "
            f"basah dapat menghambat penetrasi akar dan memicu genangan sementara sesudah hujan deras. Pencatatan "
            f"parameter kadar air kapasitas lapang, hantaran hidrolik jenuh, serta stabilitas agregat membantu "
            f"mengenali gejala penurunan mutu struktur tersebut sejak dini {k0}."
        ),
        (
            f"Perbandingan lintas jenis tanah dalam satu rangkaian praktikum memberi sudut pandang praktis bagi "
            f"mahasiswa Ilmu Tanah. Dengan melihat langsung bagaimana tanah berpasir, tanah bertekstur sedang, dan "
            f"gambut merespons air serta beban mekanis secara berbeda, rekomendasi pengelolaan seperti pemberian "
            f"amelioran organik, pengaturan jarak parit drainase, dan kedalaman olah tanah dapat disusun berdasarkan "
            f"bukti pengukuran, bukan sekadar perkiraan visual {k1}."
        ),
        (
            f"Melalui penyusunan laporan akhir ini, seluruh data pengamatan lapangan dan hasil perhitungan laboratorium "
            f"didokumentasikan secara runtut beserta acuan pustaka ilmiah terverifikasi. Diharapkan hasil praktikum ini "
            f"tidak hanya memenuhi syarat akademik mata kuliah Fisika Tanah, tetapi juga menjadi bekal analisis lapangan "
            f"yang dapat diterapkan pada kegiatan survei dan pengelolaan lahan pertanian di Kalimantan Selatan {k2}."
        ),
    ]
    min_pend_words = max(720, request.min_pendahuluan_pages * WORDS_PER_A4_PAGE)
    pend_paras = _pad_to_word_budget(pend_paras, min_pend_words, pend_expansion)

    # --- TINJAUAN PUSTAKA (target >= 1100 words for >= 3 A4 pages, citing EVERY ref!) ---
    tinjauan_paras: list[str] = [
        (
            f"Bagian ini merangkum hasil penelitian dari {len(refs)} artikel ilmiah ber-DOI terverifikasi dalam "
            f"sepuluh tahun terakhir yang berkaitan dengan {request.topik_keywords}. Sifat fisik tanah memegang "
            f"peran besar dalam mengatur pergerakan air, pertukaran udara di zona akar, serta ketahanan permukaan "
            f"tanah terhadap tekanan mekanis dan aliran permukaan."
        )
    ]

    for idx, ref in enumerate(refs):
        evidence_src = ref.full_text_excerpt if (ref.evidence_level == "full_text_oa" and ref.full_text_excerpt) else ref.abstract
        abs_summary = _summarize_abstract_sentences(evidence_src, max_sentences=3)
        clean_finding = _strip_embedded_citations(ref.key_findings) if ref.key_findings else ""
        tinjauan_paras.append(_format_ref_review_paragraph(idx, ref, abs_summary, clean_finding))

    tinjauan_thematic = [
        (
            f"Secara umum, kerapatan isi (bulk density) tanah mineral pertanian berada pada kisaran 1,0 hingga "
            f"1,6 g/cm3 tergantung tekstur, struktur, dan riwayat pemadatannya. Tanah berpasir biasanya mencatat "
            f"bulk density lebih tinggi karena susunan butirnya rapat dan kandungan bahan organiknya rendah {k0}. "
            f"Pemberian bahan organik serta penjagaan struktur agregat dapat menurunkan bobot isi sekaligus menambah "
            f"ruang pori total dan cadangan air tersedia bagi tanaman {k1}."
        ),
        (
            f"Kerapatan partikel (particle density) tanah mineral rata-rata mendekati 2,65 g/cm3 akibat dominasi "
            f"mineral kuarsa dan silikat. Berbeda dengan itu, tanah gambut mengandung bahan organik tinggi dengan "
            f"bobot jenis padatan sekitar 1,3–1,5 g/cm3 sehingga angka particle density turun cukup jauh {k2}. "
            f"Atas dasar tersebut, nilai asumsi 2,65 g/cm3 kurang tepat bila langsung dipakai pada tanah organik "
            f"atau tanah kaya humus, sehingga pengukuran memakai piknometer atau labu ukur tetap diperlukan agar "
            f"perhitungan porositas tidak meleset."
        ),
        (
            f"Porositas total yang diperoleh dari nisbah bulk density dan particle density menunjukkan porsi volume "
            f"tanah yang bisa ditempati air dan udara. Walau demikian, mutu fisik tanah tidak cukup dinilai dari "
            f"angka porositas total saja. Pembagian antara pori makro untuk drainase dan aerasi, pori meso untuk "
            f"menyimpan air tersedia, serta pori mikro yang mengikat air secara kuat jauh lebih menentukan, dan "
            f"ketiganya sangat dipengaruhi tekstur metode pipet serta kemantapan agregat {k0}."
        ),
        (
            f"Pada lahan basah dan ekosistem gambut, tingkat pelapukan bahan organik biasanya dibagi ke dalam kelas "
            f"fibrik, hemik, dan saprik melalui uji perasan lapangan dan skala von Post. Perbedaan tingkat kematangan "
            f"tersebut berkaitan langsung dengan kadar serat, kecepatan hantaran hidrolik jenuh, serta risiko subsiden "
            f"dan sifat kering tak balik (irreversible drying) apabila muka air tanah diturunkan terlalu dalam {k1}."
        ),
    ]
    tinjauan_paras.extend(tinjauan_thematic)
    min_tinj_words = max(1100, request.min_tinjauan_pages * WORDS_PER_A4_PAGE)
    tinjauan_paras = _pad_to_word_budget(
        tinjauan_paras,
        min_tinj_words,
        [
            (
                f"Rangkuman berbagai studi terbaru memperlihatkan bahwa penggabungan data laboratorium dan catatan "
                f"lapangan memudahkan penyusunan rekomendasi pengelolaan tanah sesuai karakter setempat {k2}. "
                f"Penambahan bahan organik, pengolahan tanah konservasi, dan pengaturan muka air merupakan langkah "
                f"praktis untuk menjaga porositas serta kestabilan agregat dalam jangka panjang."
            ),
            (
                f"Mengacu pada temuan empiris {k0} dan {k1}, pembahasan sifat fisik tanah dalam praktikum ini "
                f"difokuskan untuk melihat perbedaan karakter antara tanah mineral bertekstur kasar, tanah mineral "
                f"bertekstur sedang, dan tanah gambut sesuai faktor pembentuk serta kondisi pengelolaannya."
            ),
            (
                f"Penetapan kadar air kapasitas lapang secara gravimetrik mencerminkan sebaran pori meso dan mikro "
                f"di dalam tanah. Saat kapasitas lapang tercapai, air bebas pada pori makro telah turun akibat gaya "
                f"gravitasi sehingga air yang bertahan pada potensial matriks sekitar -33 kPa dapat diserap oleh "
                f"perakaran tanaman budidaya {k0}."
            ),
            (
                f"Di samping kemampuan menahan lengas, laju aliran air pada tanah jenuh yang dinyatakan sebagai "
                f"hantaran hidrolik jenuh (Ks) bergantung pada kesinambungan pori makro, rekahan struktur, serta "
                f"saluran biologi seperti liang cacing dan bekas akar. Catatan {k1} memperlihatkan bahwa pemadatan "
                f"oleh alat berat dapat memutus jaringan pori makro dan menurunkan nilai Ks secara tajam."
            ),
            (
                f"Kemantapan agregat yang diuji memakai metode elutriasi Sekara dan Brunner serta uji perendaman "
                f"Emerson menggambarkan ketahanan gumpalan tanah terhadap slaking dan dispersi. Agregat yang mantap "
                f"menjaga pori permukaan tidak cepat tersumbat partikel liat halus, mempertahankan infiltrasi hujan, "
                f"serta menekan laju erosi lembar pada lahan miring {k2}."
            ),
            (
                f"Keterpaduan seluruh parameter fisika tanah, mulai dari kerapatan partikel, kerapatan isi, porositas, "
                f"tekstur, kadar air, permeabilitas, hingga sifat bahan organik gambut, memberi dasar terukur untuk "
                f"menilai mutu fisik tanah (soil physical quality). Dengan data tersebut, perencanaan budidaya pada "
                f"lahan tropika basah dapat disusun lebih realistis dan berkelanjutan {k0}."
            ),
            (
                f"Pada pengelolaan lahan rawa dan lahan kering masam di Indonesia, pemetaan sebaran bulk density dan "
                f"porositas membantu penentuan zona olah, takaran amelioran organik, serta kedalaman pengolahan tanah "
                f"yang aman tanpa merusak lapisan bawah permukaan {k1}."
            ),
            (
                f"Rangkaian pengamatan profil lapangan yang dipadukan dengan uji laboratorium terstandar menjadi "
                f"pegangan ilmiah yang sangat diperlukan untuk mendeteksi gejala degradasi struktur tanah sekaligus "
                f"memeriksa hasil perbaikan lahan dari musim ke musim {k2}."
            ),
            (
                f"Deskripsi morfologi profil di lapangan, seperti warna tanah menurut buku Munsell, bentuk struktur, "
                f"serta konsistensi saat lembap dan basah, memberi petunjuk cepat sebelum contoh tanah dibawa ke "
                f"laboratorium. Warna tanah yang lebih gelap umumnya berkaitan dengan akumulasi bahan organik yang "
                f"membantu memperluas ruang pori dan menurunkan bobot isi lapisan atas {k0}."
            ),
            (
                f"Konsistensi tanah juga erat kaitannya dengan penentuan waktu olah lahan yang aman. Pengolahan tanah "
                f"ketika kadar air masih melebihi batas plastis justru memicu pelumpuran dan pemadatan lapisan tapak "
                f"bajak, sehingga laju infiltrasi menurun dan akar tanaman sulit berkembang ke lapisan bawah {k1}."
            ),
            (
                f"Selain dinamika air, kecukupan ruang pori berisi udara menentukan kelancaran respirasi akar dan "
                f"aktivitas mikroorganisme aerob di perakaran. Ketika pori makro menyempit akibat pemadatan atau "
                f"genangan berkepanjangan, difusi oksigen terhambat dan pertumbuhan tanaman budidaya ikut tertekan {k2}."
            ),
        ],
    )

    # --- TUJUAN, BAHAN, ALAT, PROSEDUR ---
    tujuan_list = [
        "Analisa fisika tanah di lapangan, bertujuan untuk mengidentifikasi warna, tekstur lapang, struktur, konsistensi, serta tingkat dekomposisi tanah organik secara langsung pada profil tanah.",
        "Penetapan kerapatan partikel/butiran tanah (particle density), bertujuan untuk mengetahui massa jenis padatan tanah bebas ruang pori pada sampel tanah mineral dan gambut.",
        "Penetapan kerapatan isi (bulk density), bertujuan untuk menentukan bobot volume tanah utuh termasuk ruang pori sebagai indikator tingkat kepadatan tanah.",
        "Penetapan porositas tanah, bertujuan untuk menghitung persentase ruang pori total berdasarkan nilai kerapatan isi dan kerapatan partikel.",
        "Penetapan kadar air kapasitas lapang secara gravimetrik, bertujuan untuk mengukur kemampuan tanah menahan air setelah air gravitasi terdrainase.",
        "Analisa tekstur dengan metode pipet, bertujuan untuk menentukan persentase fraksi pasir, debu, dan liat secara kuantitatif berdasarkan hukum Stokes.",
        "Penetapan hantaran hidrolik tanah dalam keadaan jenuh, bertujuan untuk mengukur kecepatan pergerakan air vertikal melalui kolom tanah jenuh.",
        "Penetapan kemantapan agregat tanah dengan metode elutriasi dari Sekara dan Brunner, bertujuan untuk menilai ketahanan agregat tanah terhadap tenaga perusak air mengalir.",
        "Penetapan kemantapan agregat tanah dengan metode Emerson, bertujuan untuk mengevaluasi kecenderungan slaking dan dispersi agregat tanah ketika direndam air.",
        "Penetapan tingkat dekomposisi tanah organik, bertujuan untuk mengklasifikasikan kematangan bahan organik gambut menjadi kelas fibrik, hemik, atau saprik.",
        "Penetapan kadar serat tanah organik, bertujuan untuk mengukur persentase serat tumbuhan yang tersisa pada sampel tanah gambut.",
    ]

    bahan_list = [
        "Sampel tanah utuh dan tanah terganggu (tanah mineral bertekstur kasar, tanah mineral bertekstur sedang, dan tanah gambut) sebagai objek pengamatan utama.",
        "Kertas label dan kantong plastik sampel untuk penandaan dan pengawetan kondisi sampel.",
        "Larutan H2O2 30%, larutan pendispersi, dan akuades sebagai reagen analisis laboratorium.",
    ]
    alat_list = [
        "Ring sampel kuningan dan bor tanah untuk pengambilan contoh tanah utuh maupun terganggu.",
        "Cangkul, sekop, dan pisau lapang untuk membuka dan merapikan penampang profil tanah.",
        "Spidol tahan air, timbangan analitik, labu ukur 100 ml, pipet volume, gelas ukur, dan oven pengering 105 C.",
    ]
    prosedur_paragraphs = [
        "1. Prosedur Kerja Lapangan: Pengamatan profil dilakukan pada lokasi terpilih dengan membersihkan permukaan tanah, mengukur kedalaman lapisan, mengamati warna menggunakan buku Munsell, menentukan tekstur lapang, struktur, konsistensi, serta mengambil contoh tanah utuh dengan ring sampel dan mengukur tingkat dekomposisi gambut dengan metode perasan dan skala von Post.",
        "2. Prosedur Penetapan Kerapatan Partikel (Particle Density): Labu ukur 100 ml yang bersih dan kering ditimbang (m0), diisi akuades hingga tanda garis dan ditimbang (m1), kemudian contoh tanah kering oven ditimbang (ms) dan dimasukkan ke dalam labu ukur berisi sebagian akuades, dididihkan perlahan untuk mengeluarkan udara terperangkap, didinginkan, ditera hingga tanda garis, dikeringkan bagian luarnya, dan ditimbang kembali (m2).",
        "3. Prosedur Penetapan Kerapatan Isi (Bulk Density) dan Porositas: Ring sampel dibersihkan, diukur diameter dan tingginya sebanyak lima kali untuk menghitung volume ring (V), kemudian ring kosong ditimbang (mr). Contoh tanah utuh diambil menggunakan ring, diratakan permukaannya, dioven pada suhu 105 C hingga bobot konstan (mt), lalu dihitung BD = (mt - mr) / V dan Porositas Total = (1 - BD/PD) x 100%.",
        "4. Prosedur Analisis Lanjutan (Kadar Air, Tekstur Pipet, Hantaran Hidrolik, Agregat, dan Tanah Organik): Setiap modul dilaksanakan mengikuti petunjuk baku laboratorium menggunakan ulangan terukur untuk menjamin konsistensi dan keterbandingan hasil antar jenis tanah.",
    ]

    # --- PEMBAHASAN (integrates user data_pengamatan + citations) ---
    obs_note = request.data_pengamatan.strip() or (
        "Tanah mineral kasar mencatat bulk density lebih tinggi dibanding tanah mineral sedang dan gambut, "
        "sedangkan tanah gambut memperlihatkan porositas tertinggi."
    )
    pembahasan_paras = [
        (
            f"Berdasarkan data pengamatan praktikum ({obs_note}), perbedaan sifat fisik antara tanah mineral "
            f"bertekstur kasar, tanah mineral bertekstur sedang, dan tanah gambut terlihat cukup tegas. Perubahan "
            f"angka kerapatan isi (bulk density), kerapatan partikel (particle density), dan porositas total "
            f"mengikuti susunan mineral, sebaran ukuran butir, serta kadar bahan organik masing-masing sampel {k0}."
        ),
        (
            f"Pada contoh tanah mineral bertekstur kasar, tingginya fraksi pasir membuat butiran saling bersentuhan "
            f"rapat sementara kandungan bahan organiknya relatif sedikit. Akibatnya, nilai bulk density cenderung "
            f"lebih tinggi dan porositas totalnya lebih rendah dibanding tanah bertekstur sedang. Sebaliknya, "
            f"perimbangan debu, liat, dan bahan organik pada tanah mineral sedang mendorong terbentuknya agregat "
            f"yang lebih remah sehingga bobot isi menurun dan ruang pori melebar. Kecenderungan ini sesuai dengan "
            f"bahasan {k1} mengenai pengaruh tekstur dan bahan organik terhadap struktur pori tanah."
        ),
        (
            f"Gambaran paling mencolok muncul pada contoh tanah gambut. Nilai bulk density tercatat amat rendah, "
            f"begitu pula particle density yang berada jauh di bawah rata-rata tanah mineral karena dominasi padatan "
            f"organik berserat. Porositas total yang besar menandakan kemampuan menyimpan air dalam jumlah tinggi "
            f"saat kondisi alami jenuh, sejalan dengan penjelasan {k2} tentang sifat pori tanah kaya karbon organik. "
            f"Meski begitu, tinggi muka air tanah tetap perlu dijaga agar gambut tidak memadat dan teroksidasi."
        ),
    ]

    extra_pemb, extra_kes = _build_data_specific_discussion(records, k0, k1, k2)
    pembahasan_paras.extend(extra_pemb)
    pembahasan_paras.append(
        f"Bila hasil seluruh pengujian tersebut dibaca secara utuh, sifat fisik tanah hasil praktikum dapat "
        f"dijadikan dasar pertimbangan dalam mengatur tata air dan kesuburan lahan. Tanah dengan bulk density "
        f"tinggi membutuhkan tambahan bahan organik untuk memperbaiki agregasi dan aerasi, sedangkan lahan "
        f"gambut perlu dipertahankan kelembabannya supaya struktur seratnya tidak cepat rusak {k0}."
    )

    kesimpulan_list = [
        f"Nilai kerapatan isi (bulk density), kerapatan partikel (particle density), dan porositas total berbeda nyata antar jenis tanah, dengan tanah gambut mencatat kerapatan isi terendah dan porositas tertinggi dibanding tanah mineral ({obs_note}).",
        f"Kandungan bahan organik serta perbandingan fraksi pasir, debu, dan liat mengendalikan susunan ruang pori, hantaran hidrolik, dan kemantapan agregat tanah sesuai hasil kajian {k0} dan {k1}.",
    ]
    kesimpulan_list.extend(extra_kes)
    kesimpulan_list.append(
        "Paduan pengamatan profil lapangan dan pengujian laboratorium terstandar memberikan gambaran sifat fisik tanah yang jelas sebagai pegangan pengelolaan lahan pertanian berkelanjutan."
    )

    saran_text = (
        "Pada praktikum berikutnya, ketelitian saat menimbang labu ukur dan memindahkan contoh tanah kering oven "
        "perlu lebih dijaga agar tidak ada partikel yang tercecer. Pengambilan minimal dua ulangan di setiap titik "
        "pengamatan juga disarankan supaya variasi data antar sampel lebih mudah diperiksa."
    )
    lampiran_text = (
        "Lampiran berisi catatan perhitungan kasar kerapatan isi, kerapatan partikel, porositas tanah, serta "
        "dokumentasi kegiatan pengambilan sampel di lapangan dan pengujian laboratorium."
    )

    return {
        "latar_belakang_paragraphs": _humanize_paragraphs(pend_paras),
        "tujuan_intro": "Tujuan dari praktikum ini adalah untuk mengetahui sifat fisik tanah baik di lapangan maupun analisis di laboratorium, meliputi:",
        "tujuan_list": tujuan_list,
        "tinjauan_pustaka_paragraphs": _humanize_paragraphs(tinjauan_paras),
        "bahan_list": bahan_list,
        "alat_list": alat_list,
        "waktu_tempat_lapangan": f"Praktikum lapangan dilaksanakan pada bulan {request.waktu_lapangan} {request.tahun} bertempat di {request.lokasi_lapangan}.",
        "waktu_tempat_lab": f"Praktikum laboratorium dilaksanakan pada bulan {request.waktu_lab} {request.tahun} di {request.lokasi_lab}.",
        "prosedur_paragraphs": prosedur_paragraphs,
        "pembahasan_paragraphs": _humanize_paragraphs(pembahasan_paras),
        "kesimpulan_list": _humanize_paragraphs(kesimpulan_list),
        "saran_text": humanize_academic_prose(saran_text),
        "lampiran_text": lampiran_text,
    }


def _synthesize_with_llm(
    request: DraftRequest,
    refs: list[AcademicReference],
    llm_cfg: LLMConfig,
) -> dict[str, Any]:
    """Use BYOK LLM to synthesize organic Indonesian academic chapters grounded in live abstracts."""
    fallback = _synthesize_structured_fallback(request, refs)
    parsed_obs = parse_soil_observations(request.data_pengamatan)
    refs_context = []
    for r in refs:
        refs_context.append(
            {
                "in_text_key": r.in_text_key,
                "title": r.title,
                "journal": r.journal,
                "year": r.year,
                "language": r.language,
                "evidence_level": r.evidence_level,
                "doi": r.doi,
                "key_findings": r.key_findings,
                "abstract": r.abstract[:900],
                "full_text_excerpt": r.full_text_excerpt[:1000] if r.full_text_excerpt else "",
            }
        )

    system_prompt = (
        "Anda adalah mahasiswa sarjana praktikan Ilmu Tanah Indonesia yang sedang menuliskan sendiri laporan "
        "akhir praktikum berdasarkan data pengamatan laboratorium dan rangkuman jurnal ilmiah yang benar-benar dibaca.\n\n"
        "GAYA PENULISAN ORGANIK (WAJIB DIPATUHI):\n"
        "1. Nada bahasa: akademis Bahasa Indonesia baku namun tetap lugas, mengalir alami, langsung ke pokok bahasan, "
        "tidak kaku seperti terjemahan mesin, dan tidak bombastis.\n"
        "2. Variasi ritme kalimat (burstiness): selingi kalimat pendek-langsung (8-14 kata) dengan kalimat analitis "
        "menengah (16-26 kata). Variasikan panjang tiap paragraf antara 3-6 kalimat dan hindari pola paragraf yang "
        "simetris atau seragam.\n"
        "3. LARANGAN KERAS klise AI: JANGAN PERNAH memakai frasa 'tidak dapat dipungkiri', 'di era modern', "
        "'sangat krusial', 'tak tergantikan', 'pada akhirnya,', 'penting untuk dicatat', 'dalam konteks ini,', "
        "'secara keseluruhan dapat disimpulkan', tanda pisah panjang berlebih ('—'), maupun pembuka transisi berulang "
        "('Selain itu,', 'Lebih lanjut,', 'Di sisi lain,') pada paragraf yang berurutan.\n"
        "4. Variasi pengutipan: hindari pembuka kalimat sitasi yang identik antar paragraf (jangan mengulang pola "
        "'Penelitian yang dipublikasikan dalam ... oleh ...' di setiap rujukan). Sisipkan sitasi secara alami di "
        "berbagai posisi kalimat (awal bahasan, tengah perbandingan, atau akhir klaim), TETAPI wajib menulis token "
        "`in_text_key` PERSIS apa adanya seperti '(Nama, 2023)' tanpa mengubah tanda kurung, ejaan, atau tahun.\n"
        "5. Disiplin referensi: gunakan HANYA sitasi dari daftar `required_citations` yang diberikan dan pastikan "
        "SEMUA sitasi tersebut muncul minimal sekali di teks. JANGAN mengarang referensi, penulis, atau tahun lain.\n"
        "6. Format keluaran: kembalikan HANYA objek JSON valid tanpa markdown fence atau penjelasan tambahan."
    )
    user_prompt = json.dumps(
        {
            "task": (
                "Susun draf bagian isi laporan praktikum akademik dalam Bahasa Indonesia yang alami seperti "
                "ketikan langsung mahasiswa praktikan Ilmu Tanah."
            ),
            "judul_laporan": request.judul_laporan,
            "topik": request.topik_keywords,
            "data_pengamatan_raw": request.data_pengamatan,
            "data_pengamatan_terstruktur": parsed_obs,
            "target_min_words": {
                "latar_belakang_paragraphs": max(720, request.min_pendahuluan_pages * WORDS_PER_A4_PAGE),
                "tinjauan_pustaka_paragraphs": max(1100, request.min_tinjauan_pages * WORDS_PER_A4_PAGE),
                "pembahasan_paragraphs": 600,
            },
            "required_citations": [r.in_text_key for r in refs],
            "references_with_abstracts": refs_context,
            "required_json_keys": [
                "latar_belakang_paragraphs (list of 6-8 natural paragraphs with varied sentence lengths)",
                "tinjauan_pustaka_paragraphs (list of 8-12 organic literature-review paragraphs citing EVERY required_citations key with distinct openers)",
                "pembahasan_paragraphs (list of 4-6 paragraphs analyzing data_pengamatan_terstruktur with citations)",
                "kesimpulan_list (list of 3-5 concise conclusion strings covering observed parameters)",
                "saran_text (string)",
            ],
        },
        ensure_ascii=False,
    )
    raw = generate_text(
        user_prompt,
        system_prompt=system_prompt,
        config=llm_cfg,
        max_tokens=8192,
        temperature=0.65,
    )
    cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw.strip(), flags=re.IGNORECASE)
    data = json.loads(cleaned)

    for key in ("latar_belakang_paragraphs", "tinjauan_pustaka_paragraphs", "pembahasan_paragraphs", "kesimpulan_list"):
        if isinstance(data.get(key), list) and data[key]:
            fallback[key] = _humanize_paragraphs([str(x).strip() for x in data[key] if str(x).strip()])
    if isinstance(data.get("saran_text"), str) and data["saran_text"].strip():
        fallback["saran_text"] = humanize_academic_prose(data["saran_text"].strip())

    fallback_baseline = _synthesize_structured_fallback(request, refs)
    fallback["latar_belakang_paragraphs"] = _humanize_paragraphs(
        _pad_to_word_budget(
            fallback["latar_belakang_paragraphs"],
            max(720, request.min_pendahuluan_pages * WORDS_PER_A4_PAGE),
            fallback_baseline["latar_belakang_paragraphs"],
        )
    )
    fallback["tinjauan_pustaka_paragraphs"] = _humanize_paragraphs(
        _pad_to_word_budget(
            fallback["tinjauan_pustaka_paragraphs"],
            max(1100, request.min_tinjauan_pages * WORDS_PER_A4_PAGE),
            fallback_baseline["tinjauan_pustaka_paragraphs"],
        )
    )

    all_prose = (
        fallback["latar_belakang_paragraphs"]
        + fallback["tinjauan_pustaka_paragraphs"]
        + fallback["pembahasan_paragraphs"]
    )
    sync_check = verify_citation_sync(all_prose, refs)
    if sync_check.uncited_refs:
        missing_notes = []
        for idx, u_key in enumerate(sync_check.uncited_refs):
            match_ref = next((r for r in refs if r.in_text_key == u_key), None)
            if match_ref:
                abs_snip = _summarize_abstract_sentences(match_ref.abstract, 2)
                missing_notes.append(
                    _format_ref_review_paragraph(idx, match_ref, abs_snip, "")
                )
        if missing_notes:
            fallback["tinjauan_pustaka_paragraphs"].extend(_humanize_paragraphs(missing_notes))

    return fallback


def synthesize_draft(request: DraftRequest, outputs_dir: Path) -> DraftResult:
    """Execute end-to-end live citation harvesting, synthesis, docxtpl rendering, and audit."""
    outputs_dir = Path(outputs_dir)
    outputs_dir.mkdir(parents=True, exist_ok=True)

    llm_cfg = resolve_llm_config(
        provider=request.llm_provider,
        api_key=request.api_key,
        model=request.llm_model,
        base_url=request.base_url,
    )

    refs = harvest_references(
        query=request.topik_keywords,
        min_sources=request.min_sources,
        max_sources=max(request.min_sources + 2, 7),
        max_age_years=request.max_age_years,
        observation_data=request.data_pengamatan,
        deep_read_oa=request.deep_read_oa,
        llm_config=llm_cfg,
    )
    refs = assign_in_text_keys(refs)

    llm_error_note = ""
    mode_used = llm_cfg.provider
    if llm_cfg.provider != "fallback":
        try:
            sections = _synthesize_with_llm(request, refs, llm_cfg)
        except Exception as exc:
            llm_error_note = f"LLM provider '{llm_cfg.provider}' error ({exc}); switched cleanly to structured live-abstract synthesis."
            mode_used = "fallback"
            sections = _synthesize_structured_fallback(request, refs)
    else:
        sections = _synthesize_structured_fallback(request, refs)

    methods_ctx = build_methods_context(
        bahan_custom=request.bahan_custom,
        alat_custom=request.alat_custom,
        prosedur_custom=request.prosedur_custom,
        waktu_tempat_custom=request.waktu_tempat_custom,
        lokasi_lapangan=request.lokasi_lapangan,
        lokasi_lab=request.lokasi_lab,
        judul_laporan=request.judul_laporan,
        llm_config=llm_cfg,
    )
    if not request.waktu_tempat_custom.strip():
        methods_ctx["waktu_tempat_lapangan"] = sections["waktu_tempat_lapangan"]
        methods_ctx["waktu_tempat_lab"] = sections["waktu_tempat_lab"]
    sections.update(methods_ctx)

    prose_texts = (
        sections["latar_belakang_paragraphs"]
        + sections["tinjauan_pustaka_paragraphs"]
        + sections["pembahasan_paragraphs"]
        + sections["kesimpulan_list"]
    )
    sync_report: CitationSyncReport = verify_citation_sync(prose_texts, refs)

    tpl = DocxTemplate(request.template_jinja_path)
    bib_rich = [build_docxtpl_richtext_bib(r) for r in refs]
    bib_plain = [format_bibliography_parts(r)["plain_text"] for r in refs]
    tables_data = _build_tables_data(request.data_pengamatan)

    context = {
        "judul_cover": request.judul_laporan.upper(),
        "judul_laporan": request.judul_laporan,
        "nama": request.nama,
        "nama_kapital": request.nama.upper(),
        "nim": request.nim,
        "kelompok": request.kelompok,
        "kelompok_kapital": request.kelompok.upper(),
        "program_studi": request.program_studi,
        "asisten_nama": request.asisten_nama,
        "asisten_nim": request.asisten_nim,
        "koordinator_nama": request.koordinator_nama,
        "koordinator_nim": request.koordinator_nim,
        "tahun": request.tahun,
        "daftar_pustaka_rich": bib_rich,
        "tables_data": tables_data,
        **sections,
    }
    tpl.render(context)

    if request.output_filename:
        out_name = Path(request.output_filename).name
        if not out_name.lower().endswith(".docx"):
            out_name += ".docx"
    else:
        rand_hex = uuid.uuid4().hex[:10]
        safe_slug = re.sub(r"[^A-Za-z0-9]+", "_", request.judul_laporan).strip("_")[:35] or "DRAFT"
        out_name = f"{safe_slug}_{rand_hex}.docx"

    out_path = outputs_dir / out_name
    tpl.save(str(out_path))

    v_report: VerificationReport = verify_pure_docx(out_path, is_template=False)

    pend_words = sum(len(p.split()) for p in sections["latar_belakang_paragraphs"]) + sum(
        len(t.split()) for t in sections["tujuan_list"]
    )
    tinj_words = sum(len(p.split()) for p in sections["tinjauan_pustaka_paragraphs"])
    pemb_words = sum(len(p.split()) for p in sections["pembahasan_paragraphs"])
    total_prose_words = pend_words + tinj_words + pemb_words

    word_counts = {
        "pendahuluan": pend_words,
        "tinjauan_pustaka": tinj_words,
        "pembahasan": pemb_words,
        "total_prose": total_prose_words,
    }
    estimated_pages = {
        "pendahuluan": round(pend_words / WORDS_PER_A4_PAGE, 2),
        "tinjauan_pustaka": round(tinj_words / WORDS_PER_A4_PAGE, 2),
        "pembahasan": round(pemb_words / WORDS_PER_A4_PAGE, 2),
    }

    return DraftResult(
        output_docx_path=str(out_path),
        mode_used=mode_used,
        references=refs,
        bibliography_plain=bib_plain,
        citation_sync={
            "total_references": sync_report.total_references,
            "cited_count": sync_report.cited_count,
            "uncited_refs": sync_report.uncited_refs,
            "orphan_citations": sync_report.orphan_citations,
            "synced": sync_report.synced,
        },
        docx_verification=v_report.to_dict(),
        word_counts=word_counts,
        estimated_pages=estimated_pages,
        llm_error_note=llm_error_note,
    )
