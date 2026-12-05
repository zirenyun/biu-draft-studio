"""Tests for multi-parameter soil parser, CSV upload, UUID/cleanup, host/port, and APP_PASSCODE."""

import os
import time
from pathlib import Path

from docx import Document
from fastapi.testclient import TestClient

from src.citation_live import AcademicReference, Author, assign_in_text_keys
from src.deconstructor import verify_pure_docx
from src.drafter.synthesizer import (
    DraftRequest,
    _build_tables_data,
    _synthesize_structured_fallback,
    parse_soil_observations,
)
from src.web.app import (
    OUTPUTS_DIR,
    app,
    cleanup_old_outputs,
    resolve_host_port,
)

BASE_DIR = Path(__file__).resolve().parents[1]
FISTAN_JINJA = BASE_DIR / "templates_out" / "FORMAT_FISTAN_JINJA.docx"


def _fake_refs() -> list[AcademicReference]:
    refs = [
        AcademicReference(
            title=f"Soil Physical Dynamics Study {i}",
            authors=[Author(family=f"Author{i}", given="Adi")],
            year=2020 + i,
            journal="Geoderma",
            volume="400",
            issue="1",
            pages="1-10",
            doi=f"10.1016/j.geoderma.202{i}.10{i}",
            url=f"https://doi.org/10.1016/j.geoderma.202{i}.10{i}",
            abstract=(
                "Soil bulk density, particle density, porosity, hydraulic conductivity, "
                "water retention at field capacity, and peat fiber decomposition were investigated."
            ),
            verified_doi=True,
        )
        for i in range(1, 6)
    ]
    return assign_in_text_keys(refs)


def test_extended_free_text_parser_maps_tables_and_discussion():
    raw = (
        "Tanah mineral kasar: BD 1.48, PD 2.65, KA lapang 18.2, Kapasitas lapang 29.4, "
        "Pasir 68, Debu 20, Liat 12, Ks 8.4; "
        "Tanah gambut: BD 0.22, PD 1.45, von Post H4, Kadar serat 68, Kadar abu 7.5"
    )
    recs = parse_soil_observations(raw)
    assert len(recs) == 2
    assert recs[0]["porositas"] == "44.15"
    assert recs[0]["tekstur_usda"] == "Lempung Berpasir"
    assert recs[0]["ks_kelas"] == "Agak Cepat"
    assert recs[0]["ka_selisih"] == "11.20"
    assert recs[1]["kematangan_von_post"] == "Hemik"
    assert recs[1]["klasifikasi_serat"] == "Fibrik"
    assert recs[1]["bahan_organik"] == "92.50"

    tables = _build_tables_data(raw)
    assert tables["t3"][0][2] == "H4"
    assert tables["t3"][0][5] == "Hemik"
    assert tables["t6"][0][4] == "44.15"
    assert tables["t7"][0][4] == "11.20"
    assert tables["t8"][0][5] == "Lempung Berpasir"
    assert tables["t10"][0][2] == "8.4"
    assert tables["t10"][0][3] == "Agak Cepat"
    assert tables["t13"][0][2] == "7.5"
    assert tables["t13"][0][3] == "92.50"
    assert tables["t14"][0][4] == "68"
    assert tables["t14"][0][5] == "Fibrik"

    req = DraftRequest(
        template_jinja_path=str(FISTAN_JINJA),
        data_pengamatan=raw,
    )
    sections = _synthesize_structured_fallback(req, _fake_refs())
    pemb_joined = "\n".join(sections["pembahasan_paragraphs"])
    kes_joined = "\n".join(sections["kesimpulan_list"])
    assert "Lempung Berpasir" in pemb_joined
    assert "8.4 cm/jam" in pemb_joined
    assert "von Post H4" in pemb_joined
    assert "kapasitas lapang 29.4%" in pemb_joined
    assert "Lempung Berpasir" in kes_joined
    assert "von Post H4" in kes_joined


def test_csv_upload_populates_tables_via_web_generate(monkeypatch):
    refs = _fake_refs()
    monkeypatch.setattr("src.drafter.synthesizer.harvest_references", lambda **kwargs: list(refs))

    csv_payload = (
        "jenis_tanah,bd,pd,ka_lapang,ka_kapasitas_lapang,pasir,debu,liat,ks,von_post,kadar_serat\n"
        "Mineral Kasar,1.50,2.65,16.0,27.5,72,18,10,9.1,,\n"
        "Gambut Hemik,0.24,1.45,195.0,245.0,,,,,H5,52\n"
    ).encode("utf-8")

    client = TestClient(app)
    res = client.post(
        "/api/generate",
        data={
            "template_stem": "FORMAT_FISTAN",
            "judul_laporan": "UJI CSV FISIKA TANAH",
            "nama": "TESTER CSV",
            "nim": "2310512110777",
            "kelompok": "KELOMPOK 9",
            "llm_provider": "fallback",
        },
        files={"csv_file": ("pengamatan.csv", csv_payload, "text/csv")},
    )
    assert res.status_code == 200
    payload = res.json()
    assert payload["citation_sync"]["synced"] is True
    assert payload["docx_verification"]["passed"] is True

    out_path = OUTPUTS_DIR / payload["output_filename"]
    try:
        doc = Document(str(out_path))
        # Table indices: 0=KV, 1=Sig, 2..15 = Tabel 1..14
        t8_cells = [c.text for c in doc.tables[9].rows[1].cells]  # Tabel 8
        t14_cells = [c.text for c in doc.tables[15].rows[1].cells]  # Tabel 14
        assert "Lempung Berpasir" in t8_cells
        assert "52" in t14_cells
        assert "Hemik" in t14_cells
        assert verify_pure_docx(out_path, is_template=False).passed is True
    finally:
        if out_path.exists():
            out_path.unlink()


def test_cleanup_old_outputs_deletes_expired_only(tmp_path):
    old_file = tmp_path / "OLD_REPORT_1234567890.docx"
    fresh_file = tmp_path / "FRESH_REPORT_abcdef1234.docx"
    bench_file = tmp_path / "BENCHMARK_FISTAN_DRAFT.docx"

    for f in (old_file, fresh_file, bench_file):
        f.write_bytes(b"PK\x03\x04dummy")

    stale_ts = time.time() - 7500
    os.utime(old_file, (stale_ts, stale_ts))
    os.utime(bench_file, (stale_ts, stale_ts))

    removed = cleanup_old_outputs(outputs_dir=tmp_path, max_age_seconds=7200)
    assert removed == 1
    assert not old_file.exists()
    assert fresh_file.exists()
    assert bench_file.exists()


def test_app_passcode_gate_protects_api_and_download(monkeypatch):
    refs = _fake_refs()
    monkeypatch.setenv("APP_PASSCODE", "rahasia123")
    monkeypatch.setattr("src.web.app.harvest_references", lambda **kwargs: list(refs))
    monkeypatch.setattr("src.drafter.synthesizer.harvest_references", lambda **kwargs: list(refs))

    client = TestClient(app)

    # Public routes always accessible (healthcheck + UI with passcode field)
    assert client.get("/health").status_code == 200
    r_home = client.get("/")
    assert r_home.status_code == 200
    assert 'id="app_passcode"' in r_home.text

    # Protected endpoints fail 401 without passcode
    assert client.post("/api/harvest-preview", json={"query": "soil bulk density"}).status_code == 401
    assert client.get("/api/download/templates_out/FORMAT_FISTAN_HUMAN.docx").status_code == 401
    assert client.post("/api/generate", data={"template_stem": "FORMAT_FISTAN"}).status_code == 401

    # Succeed with X-App-Passcode header and ?passcode= query
    r_prev = client.post(
        "/api/harvest-preview",
        json={"query": "soil bulk density"},
        headers={"X-App-Passcode": "rahasia123"},
    )
    assert r_prev.status_code == 200

    r_dl = client.get("/api/download/templates_out/FORMAT_FISTAN_HUMAN.docx?passcode=rahasia123")
    assert r_dl.status_code == 200


def test_resolve_host_port_for_local_hf_and_railway(monkeypatch):
    for var in ("HOST", "PORT", "SPACE_ID", "RAILWAY_ENVIRONMENT", "RAILWAY_PROJECT_ID"):
        monkeypatch.delenv(var, raising=False)

    assert resolve_host_port() == ("127.0.0.1", 8080)

    monkeypatch.setenv("SPACE_ID", "user/biu-draft-studio")
    assert resolve_host_port() == ("0.0.0.0", 7860)

    monkeypatch.delenv("SPACE_ID", raising=False)
    monkeypatch.setenv("PORT", "9123")
    assert resolve_host_port() == ("0.0.0.0", 9123)
