"""Tests for Prosedur Kerja PDF formatting fidelity and custom Bahan/Alat/Prosedur structuring."""

from __future__ import annotations

import io
import json
import sys
from pathlib import Path
from unittest.mock import patch

import fitz
from docx import Document
from docxtpl import DocxTemplate
from fastapi.testclient import TestClient
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.citation_live.harvester import AcademicReference
from src.deconstructor.slot_synthesizer import verify_pure_docx
from src.drafter.llm_client import LLMConfig
from src.drafter.methods_builder import (
    DEFAULT_FISTAN_PROSEDUR,
    build_methods_context,
    parse_custom_methods_text,
)
from src.web.app import app


def _dummy_refs() -> list[AcademicReference]:
    return [
        AcademicReference(
            title=f"Study on Soil Physical Quality and Porosity Dynamics {i}",
            authors=[{"family": "Rahman", "given": "A."}, {"family": "Sari", "given": "D."}],
            year=2022 + (i % 3),
            journal="Geoderma" if i % 2 == 0 else "Jurnal Tanah Tropika",
            doi=f"10.1016/j.geoderma.2023.10000{i}",
            url=f"https://doi.org/10.1016/j.geoderma.2023.10000{i}",
            abstract=(
                "Soil bulk density, particle density, and total porosity strongly govern root aeration, "
                "water retention at field capacity, and saturated hydraulic conductivity in mineral and peat soils."
            ),
            source="openalex",
            verified_doi=True,
            language="en" if i % 2 == 0 else "id",
        )
        for i in range(1, 6)
    ]


def _render_minimal_from_fistan_template(tmp_path: Path, methods_ctx: dict) -> Path:
    jinja_tpl = ROOT / "templates_out" / "FORMAT_FISTAN_JINJA.docx"
    assert jinja_tpl.exists(), "FORMAT_FISTAN_JINJA.docx must exist"
    tpl = DocxTemplate(str(jinja_tpl))
    ctx = {
        "judul_cover": "LAPORAN AKHIR PRAKTIKUM FISIKA TANAH",
        "judul_laporan": "Laporan Akhir Praktikum Fisika Tanah",
        "nama": "BUDI SANTOSO",
        "nama_kapital": "BUDI SANTOSO",
        "nim": "2310512110001",
        "kelompok": "KELOMPOK 1",
        "kelompok_kapital": "KELOMPOK 1",
        "program_studi": "Ilmu Tanah",
        "asisten_nama": "Asisten",
        "asisten_nim": "111",
        "koordinator_nama": "Koordinator",
        "koordinator_nim": "222",
        "tahun": "2026",
        "latar_belakang_paragraphs": ["Paragraf latar belakang uji coba."],
        "tujuan_intro": "Tujuan praktikum meliputi:",
        "tujuan_list": ["Tujuan satu."],
        "tinjauan_pustaka_paragraphs": ["Paragraf tinjauan pustaka uji coba."],
        "tables_data": {f"tabel_{i}": [["1", "Sampel", "-", "-", "-", "-"]] for i in range(1, 15)},
        "pembahasan_paragraphs": ["Paragraf pembahasan uji coba."],
        "kesimpulan_list": ["Kesimpulan uji coba."],
        "saran_text": "Saran uji coba.",
        "daftar_pustaka_rich": [],
        "lampiran_text": "Lampiran uji coba.",
        **methods_ctx,
    }
    tpl.render(ctx)
    out = tmp_path / "rendered_methods.docx"
    tpl.save(str(out))
    return out


def test_default_fistan_procedures_render_clean_subheadings_italics_and_bodylist(tmp_path: Path) -> None:
    ctx = build_methods_context()
    assert len(ctx["prosedur_sections"]) == len(DEFAULT_FISTAN_PROSEDUR) == 11

    out_docx = _render_minimal_from_fistan_template(tmp_path, ctx)
    audit = verify_pure_docx(out_docx)
    assert audit.passed is True
    assert audit.unrendered_jinja_tags == []

    doc = Document(str(out_docx))
    subsub = [p for p in doc.paragraphs if p.style.name == "SubSubHeading"]
    sub_texts = [p.text.strip() for p in subsub]
    assert "Prosedur kerja lapangan" in sub_texts
    assert "Prosedur kerja analisis penetapan kerapatan partikel tanah (particle density)" in sub_texts
    assert "Prosedur kerja analisis penetapan kerapatan isi tanah (bulk density)" in sub_texts

    # Verify "(particle density)" heading contains both bold non-italic and bold italic runs
    pd_para = next(p for p in subsub if "particle density" in p.text.lower())
    italic_runs = [r.text for r in pd_para.runs if r.italic and r.bold]
    assert any("particle density" in txt.lower() for txt in italic_runs)

    # Verify BodyList hanging indent steps exist without duplicated numbering ("1. 1.")
    list_paras = [p for p in doc.paragraphs if p.style.name == "BodyList"]
    assert len(list_paras) > 25
    assert all(not p.text.strip().startswith("1. 1.") for p in list_paras)
    assert any("Labu ukur 100 ml" in p.text for p in list_paras)
    assert list_paras[0].style.paragraph_format.left_indent.cm > 1.0
    assert list_paras[0].style.paragraph_format.first_line_indent.cm < 0


def test_keyless_custom_methods_parser_handles_messy_combined_draft() -> None:
    messy_dump = """
BAHAN DAN METODE
Bahan dan Alat
Bahan
Bahan yang digunakan pada praktikum ini adalah sebagai berikut:
- Tanah Mineral Kasar
- Aquades
- Hidrogen peroksida (H2O2) 30%

Alat
- Ring Sample
- Labu ukur 100 ml

Waktu dan Tempat
Praktikum lapangan dilaksanakan pada 26 September 2026 bertempat di Cindai Alus.
Praktikum laboratorium dilaksanakan pada 23 Oktober 2026 di Lab Fisika Tanah ULM.

Prosedur Kerja
Prosedur kerja lapangan
Adapun cara pengambilan contoh tanah tak terusik adalah:
1. 1. Ring sample dibersihkan dari kotoran dan ditimbang.
![diagram](media/image1.png)
Gambar 1. Langkah pengambilan ring sampel
2. Masukkan ring sample tegak lurus ke dalam tanah.
| col1 | col2 |
| --- | --- |

Prosedur kerja analisis penetapan kerapatan partikel tanah (particle density)
1. Labu ukur 100 ml ditimbang kosong (m0).
2. Diisi akuades hingga tanda garis dan ditimbang (m1).
"""
    parsed = parse_custom_methods_text(
        prosedur_text=messy_dump,
        default_lapangan="Default lap",
        default_lab="Default lab",
    )
    assert parsed["bahan_list"] == [
        "Tanah Mineral Kasar",
        "Aquades",
        "Hidrogen peroksida (H2O2) 30%",
    ]
    assert parsed["alat_list"] == ["Ring Sample", "Labu ukur 100 ml"]
    assert "26 September 2026" in parsed["waktu_tempat_lapangan"]
    assert "23 Oktober 2026" in parsed["waktu_tempat_lab"]
    assert len(parsed["prosedur_sections"]) == 2
    first_steps = parsed["prosedur_sections"][0]["steps"]
    assert first_steps[0].startswith("Ring sample dibersihkan")
    assert all("media/image1.png" not in s and "Gambar 1." not in s and "---" not in s for s in first_steps)


def test_byok_llm_methods_structurer_and_graceful_fallback() -> None:
    fake_json = json.dumps(
        {
            "bahan_list": ["1. Tanah mineral lempung", "Akuades steril"],
            "alat_list": ["Ring sampel 5 cm", "Oven 105 C"],
            "waktu_tempat_lapangan": "Praktikum lapangan dilaksanakan di Pelaihari pada 10 November 2026.",
            "waktu_tempat_lab": "Praktikum laboratorium dilaksanakan di Lab Tanah ULM pada 17 November 2026.",
            "prosedur_sections": [
                {
                    "heading": "Prosedur kerja analisis kerapatan isi (bulk density)",
                    "intro": "",
                    "steps": ["1. Bersihkan ring sampel dan ukur diameternya.", "2. Oven contoh tanah 105 C."],
                }
            ],
        }
    )
    cfg = LLMConfig(provider="gemini", api_key="AIzaDummyKeyForUnitTest1234567890", model="gemini-2.5-flash")
    with patch("src.drafter.methods_builder.generate_text", return_value=fake_json):
        res = build_methods_context(
            prosedur_custom="Prosedur uji BD\n1. Bersihkan ring",
            judul_laporan="Uji Kustom",
            llm_config=cfg,
        )
    assert res["bahan_list"][0] == "Tanah mineral lempung"
    assert res["prosedur_sections"][0]["steps"][0] == "Bersihkan ring sampel dan ukur diameternya."
    assert len(res["prosedur_sections"][0]["heading_rich"].xml) > 10

    # If LLM raises an error, deterministic baseline is returned cleanly
    with patch("src.drafter.methods_builder.generate_text", side_effect=RuntimeError("quota limit")):
        fallback_res = build_methods_context(
            prosedur_custom="Prosedur uji BD\n1. Bersihkan ring sampel",
            judul_laporan="Uji Fallback",
            llm_config=cfg,
        )
    assert fallback_res["prosedur_sections"][0]["steps"] == ["Bersihkan ring sampel"]


def test_web_generate_accepts_custom_methods_end_to_end() -> None:
    client = TestClient(app)
    with patch("src.drafter.synthesizer.harvest_references", return_value=_dummy_refs()):
        resp = client.post(
            "/api/generate",
            data={
                "template_stem": "FORMAT_FISTAN",
                "llm_provider": "fallback",
                "judul_laporan": "LAPORAN UJI KUSTOM METODE",
                "nama": "SITI AMINAH",
                "nim": "2310512120099",
                "kelompok": "KELOMPOK 2",
                "data_pengamatan": "Tanah mineral kasar: BD 1.45, PD 2.65, Porositas 45.28",
                "bahan_custom": "Tanah gambut saprik\nAkuades bebas ion",
                "alat_custom": "Cangkul baja\nPiknometer 100 ml",
                "waktu_tempat_custom": "Dilaksanakan di Gambut tanggal 1 Mei 2026.\nDilaksanakan di Lab ULM tanggal 8 Mei 2026.",
                "prosedur_custom": (
                    "Prosedur kerja analisis penetapan kerapatan isi tanah (bulk density)\n"
                    "1. Timbang ring kosong.\n"
                    "2. Masukkan contoh tanah utuh dan oven 105 C."
                ),
            },
        )
    assert resp.status_code == 200, resp.text
    payload = resp.json()
    assert payload["docx_verification"]["passed"] is True
    assert not payload["docx_verification"]["unrendered_jinja_tags"]
    assert payload["citation_sync"]["synced"] is True

    out_file = ROOT / "outputs" / payload["output_filename"]
    assert out_file.exists()
    doc = Document(str(out_file))
    all_text = "\n".join(p.text for p in doc.paragraphs)
    assert "Tanah gambut saprik" in all_text
    assert "Piknometer 100 ml" in all_text
    assert "Dilaksanakan di Gambut tanggal 1 Mei 2026." in all_text
    assert "Timbang ring kosong." in all_text
    assert "Masukkan contoh tanah utuh dan oven 105 C." in all_text


def test_api_extract_methods_docx_pdf_and_image() -> None:
    client = TestClient(app)

    # 1. DOCX upload (keyless)
    d = Document()
    d.add_paragraph("Bahan")
    d.add_paragraph("- Tanah gambut saprik")
    d.add_paragraph("- Akuades steril")
    d.add_paragraph("Alat")
    d.add_paragraph("- Ring sampel")
    d.add_paragraph("Prosedur Kerja")
    d.add_paragraph("Prosedur kerja analisis penetapan kerapatan isi tanah (bulk density)")
    d.add_paragraph("1. Ukur diameter ring sampel.")
    d.add_paragraph("2. Oven sampel tanah pada suhu 105 C.")
    docx_buf = io.BytesIO()
    d.save(docx_buf)

    r_docx = client.post(
        "/api/extract-methods",
        files={"methods_file": ("metode.docx", docx_buf.getvalue(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
        data={"llm_provider": "fallback"},
    )
    assert r_docx.status_code == 200, r_docx.text
    j_docx = r_docx.json()
    assert j_docx["ok"] is True
    assert j_docx["mode"] == "docx"
    assert "Tanah gambut saprik" in j_docx["bahan_text"]
    assert "Ring sampel" in j_docx["alat_text"]
    assert "Ukur diameter ring sampel." in j_docx["prosedur_text"]

    # 2. Text PDF upload (keyless)
    pdf_doc = fitz.open()
    page = pdf_doc.new_page()
    page.insert_text(
        (72, 72),
        "Bahan\n- Tanah mineral pasir\nAlat\n- Labu ukur 100 ml\nProsedur Kerja\n"
        "Prosedur kerja analisis penetapan kerapatan partikel tanah (particle density)\n"
        "1. Timbang labu ukur kosong.\n2. Isi akuades sampai tanda tera.",
    )
    pdf_bytes = pdf_doc.tobytes()
    pdf_doc.close()

    r_pdf = client.post(
        "/api/extract-methods",
        files={"methods_file": ("metode.pdf", pdf_bytes, "application/pdf")},
        data={"llm_provider": "fallback"},
    )
    assert r_pdf.status_code == 200, r_pdf.text
    j_pdf = r_pdf.json()
    assert j_pdf["ok"] is True
    assert j_pdf["mode"] == "pdf_text"
    assert "Tanah mineral pasir" in j_pdf["bahan_text"]
    assert "Timbang labu ukur kosong." in j_pdf["prosedur_text"]

    # 3. Image upload: keyless returns helpful clarity notice; BYOK Vision transcribes & structures
    img = Image.new("RGB", (640, 480), color=(245, 245, 245))
    img_buf = io.BytesIO()
    img.save(img_buf, format="PNG")
    img_bytes = img_buf.getvalue()

    r_img_keyless = client.post(
        "/api/extract-methods",
        files={"methods_file": ("foto_metode.png", img_bytes, "image/png")},
        data={"llm_provider": "fallback"},
    )
    assert r_img_keyless.status_code == 200
    assert r_img_keyless.json()["mode"] == "image_needs_key"

    with patch(
        "src.drafter.methods_builder._call_vision_llm",
        return_value=(
            "Bahan\n- Tanah liat\nAlat\n- Pipet 20 ml\n"
            "Prosedur Kerja\nProsedur kerja analisis tekstur dengan metode pipet\n"
            "1. Kocok suspensi tanah."
        ),
    ), patch(
        "src.drafter.methods_builder.structure_methods_with_llm",
        side_effect=lambda **kw: kw["baseline"],
    ):
        r_img_byok = client.post(
            "/api/extract-methods",
            files={"methods_file": ("foto_metode.png", img_bytes, "image/png")},
            data={"llm_provider": "gemini", "api_key": "AIzaDummyTestKey1234567890"},
        )
    assert r_img_byok.status_code == 200, r_img_byok.text
    j_img = r_img_byok.json()
    assert j_img["ok"] is True
    assert j_img["mode"] == "image_vision"
    assert "Pipet 20 ml" in j_img["alat_text"]
    assert "Kocok suspensi tanah." in j_img["prosedur_text"]
