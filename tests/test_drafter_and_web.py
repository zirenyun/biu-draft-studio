"""Integration tests for Draft Synthesizer and FastAPI Web UI endpoints."""

import re
from pathlib import Path

from fastapi.testclient import TestClient

from src.deconstructor import verify_pure_docx
from src.web.app import OUTPUTS_DIR, TEMPLATES_OUT_DIR, app

BASE_DIR = Path(__file__).resolve().parents[1]
SAMPLE_PDF = BASE_DIR / "samples" / "FORMAT LAPORAN AKHIR FISTAN.pdf"


def test_web_health_and_homepage():
    client = TestClient(app)
    r_health = client.get("/health")
    assert r_health.status_code == 200
    assert r_health.json()["status"] == "ok"

    r_home = client.get("/")
    assert r_home.status_code == 200
    assert "DraftLab" in r_home.text
    assert "biu" not in r_home.text.lower()


def test_web_deconstruct_harvest_and_generate_flow(monkeypatch):
    from src.citation_live import AcademicReference, Author

    fake_refs = [
        AcademicReference(
            title=f"Soil Physical Dynamics in Tropical Peat and Mineral Soils {i}",
            authors=[Author(family=f"Peneliti{i}", given="Budi")],
            year=2020 + i,
            journal="Geoderma",
            volume=str(380 + i),
            issue="2",
            pages="101-112",
            doi=f"10.1016/j.geoderma.202{i}.00{i}",
            url=f"https://doi.org/10.1016/j.geoderma.202{i}.00{i}",
            abstract=(
                "Bulk density, particle density, and total soil porosity were evaluated across mineral "
                "and organic peat soil horizons. Organic matter addition reduced bulk density and "
                "significantly improved macro-porosity and saturated hydraulic conductivity."
            ),
            verified_doi=True,
        )
        for i in range(1, 6)
    ]

    monkeypatch.setattr("src.web.app.harvest_references", lambda **kwargs: list(fake_refs))
    monkeypatch.setattr("src.drafter.synthesizer.harvest_references", lambda **kwargs: list(fake_refs))

    client = TestClient(app)

    # 1. Deconstruct uploaded FISTAN PDF
    with SAMPLE_PDF.open("rb") as fh:
        r_dec = client.post(
            "/api/deconstruct",
            files={"pdf_file": ("FORMAT LAPORAN AKHIR FISTAN.pdf", fh, "application/pdf")},
            data={"stem": "WEB_TEST_FISTAN"},
        )
    assert r_dec.status_code == 200
    dec_json = r_dec.json()
    assert dec_json["stem"] == "WEB_TEST_FISTAN"
    assert dec_json["human_verification"]["passed"] is True
    assert dec_json["jinja_verification"]["passed"] is True

    # 2. Preview live citations
    r_prev = client.post(
        "/api/harvest-preview",
        json={"query": "soil bulk density, particle density", "min_sources": 5, "max_age_years": 10},
    )
    assert r_prev.status_code == 200
    assert r_prev.json()["count"] == 5

    # 3. Generate full .docx draft
    r_gen = client.post(
        "/api/generate",
        data={
            "template_stem": "WEB_TEST_FISTAN",
            "judul_laporan": "LAPORAN AKHIR PRAKTIKUM FISIKA TANAH",
            "nama": "SITI AMINAH",
            "nim": "2310512110099",
            "kelompok": "KELOMPOK 2",
            "topik_keywords": "soil bulk density, particle density, soil porosity",
            "data_pengamatan": "Tanah mineral kasar: BD 1.48 g/cm3, PD 2.65 g/cm3, Porositas 44.15%",
            "llm_provider": "fallback",
        },
    )
    assert r_gen.status_code == 200
    gen_json = r_gen.json()
    assert gen_json["citation_sync"]["synced"] is True
    assert gen_json["docx_verification"]["passed"] is True
    assert gen_json["docx_verification"]["txbx_count"] == 0
    assert gen_json["word_counts"]["pendahuluan"] >= 700
    assert gen_json["word_counts"]["tinjauan_pustaka"] >= 1100
    assert re.search(r"_[0-9a-f]{10}\.docx$", gen_json["output_filename"])

    # 4. Download generated file and verify OOXML
    out_file = OUTPUTS_DIR / gen_json["output_filename"]
    try:
        r_dl = client.get(gen_json["download_url"])
        assert r_dl.status_code == 200
        assert out_file.exists()
        assert verify_pure_docx(out_file, is_template=False).passed is True
    finally:
        for p in [
            out_file,
            TEMPLATES_OUT_DIR / "WEB_TEST_FISTAN_HUMAN.docx",
            TEMPLATES_OUT_DIR / "WEB_TEST_FISTAN_JINJA.docx",
            TEMPLATES_OUT_DIR / "WEB_TEST_FISTAN_profile.json",
        ]:
            if p.exists():
                p.unlink()
