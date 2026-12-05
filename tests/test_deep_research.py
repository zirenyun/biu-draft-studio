"""Tests for Deep Research pipeline: bilingual query planning, OA PDF reading, snowballing & evidence UI."""

import httpx
import pymupdf
from fastapi.testclient import TestClient

from src.citation_live import (
    AcademicReference,
    Author,
    assign_in_text_keys,
    extract_oa_pdf_evidence,
    harvest_references,
    plan_bilingual_queries,
)
from src.deconstructor import verify_pure_docx
from src.web.app import BASE_DIR, app


def _build_in_memory_pdf(text: str) -> bytes:
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 72), text, fontsize=11)
    raw = doc.tobytes()
    doc.close()
    return raw


def test_bilingual_query_planner_expands_en_and_id_and_observations():
    plan = plan_bilingual_queries(
        "soil bulk density, particle density, soil porosity",
        observation_data="Tanah gambut: BD 0.22, von Post H4, Kadar serat 55, Ks 8.4",
    )
    assert len(plan["en"]) >= 1
    assert len(plan["id"]) >= 1
    assert any("bulk density" in q.lower() for q in plan["en"])
    assert any(any(w in q.lower() for w in ("kerapatan isi", "gambut", "porositas")) for q in plan["id"])


def test_extract_oa_pdf_evidence_reads_pdf_and_rejects_oversized():
    sample_pdf = _build_in_memory_pdf(
        "Introduction\n\nSoil physical properties vary by land use.\n\n"
        "Results and Discussion\n\n"
        "Our experiment showed that tropical peat soil bulk density was 0.22 g/cm3 and total porosity reached 84.8% (p < 0.05). "
        "Mineral sandy loam recorded bulk density of 1.48 g/cm3 and hydraulic conductivity of 8.4 cm/h."
    )

    def handler(req: httpx.Request) -> httpx.Response:
        if "big.pdf" in str(req.url):
            return httpx.Response(200, content=b"%PDF-" + (b"0" * 5000), headers={"content-type": "application/pdf"})
        return httpx.Response(200, content=sample_pdf, headers={"content-type": "application/pdf"})

    with httpx.Client(transport=httpx.MockTransport(handler)) as client:
        excerpt, finding = extract_oa_pdf_evidence(
            "https://example.org/paper.pdf",
            keywords=["bulk density", "porosity"],
            client=client,
        )
        assert "0.22 g/cm3" in excerpt
        assert "84.8%" in finding

        # Exceeding max_bytes aborts safely without crashing
        ex_big, fd_big = extract_oa_pdf_evidence(
            "https://example.org/big.pdf",
            keywords=["bulk density"],
            max_bytes=1024,
            client=client,
        )
        assert ex_big == ""
        assert fd_big == ""


def test_harvester_bilingual_selection_and_scoring():
    def handler(req: httpx.Request) -> httpx.Response:
        url = str(req.url)
        if "api.openalex.org" in url:
            return httpx.Response(
                200,
                json={
                    "results": [
                        {
                            "id": "https://openalex.org/W1001",
                            "doi": "https://doi.org/10.1000/id.1",
                            "title": "Pengaruh Bahan Organik Terhadap Kerapatan Isi dan Porositas Tanah Gambut",
                            "publication_year": 2023,
                            "language": "id",
                            "cited_by_count": 14,
                            "best_oa_location": {"pdf_url": "https://journal.example.id/paper1.pdf"},
                            "abstract_inverted_index": {
                                w: [i]
                                for i, w in enumerate(
                                    "Penelitian ini mengukur kerapatan isi dan porositas tanah gambut di Kalimantan Selatan dengan hasil signifikan.".split()
                                )
                            },
                            "authorships": [{"author": {"display_name": "Agus Pratama"}}],
                            "primary_location": {"source": {"display_name": "Jurnal Ilmu Tanah Indonesia"}},
                            "biblio": {"volume": "12", "issue": "2", "first_page": "10", "last_page": "19"},
                        },
                        {
                            "id": "https://openalex.org/W1002",
                            "doi": "https://doi.org/10.1000/id.2",
                            "title": "Analisis Bulk Density dan Particle Density Pada Tanah Mineral Pertanian",
                            "publication_year": 2024,
                            "language": "id",
                            "cited_by_count": 8,
                            "abstract_inverted_index": {
                                w: [i]
                                for i, w in enumerate(
                                    "Penelitian ini mengevaluasi nilai bulk density dan particle density serta kadar air tanah pada lahan kering.".split()
                                )
                            },
                            "authorships": [{"author": {"display_name": "Sari Dewi"}}],
                            "primary_location": {"source": {"display_name": "Jurnal Agroteknologi"}},
                            "biblio": {"volume": "8", "issue": "1", "first_page": "45", "last_page": "54"},
                        },
                    ]
                    + [
                        {
                            "id": f"https://openalex.org/W200{i}",
                            "doi": f"https://doi.org/10.1016/en.{i}",
                            "title": f"Soil Bulk Density and Porosity Modeling {i}",
                            "publication_year": 2022 + (i % 3),
                            "language": "en",
                            "cited_by_count": 30 + i,
                            "abstract_inverted_index": {
                                w: [idx]
                                for idx, w in enumerate(
                                    f"Global assessment {i} of soil bulk density, particle density, and total soil porosity across agricultural horizons.".split()
                                )
                            },
                            "authorships": [{"author": {"display_name": f"Smith{i} John"}}],
                            "primary_location": {"source": {"display_name": "Geoderma"}},
                            "biblio": {"volume": "420", "issue": "1", "first_page": "1", "last_page": "12"},
                        }
                        for i in range(1, 5)
                    ]
                },
            )
        if "api.crossref.org" in url:
            doi_tail = url.split("/")[-1]
            return httpx.Response(
                200,
                json={
                    "message": {
                        "author": [{"family": f"Tester{doi_tail}", "given": "A."}],
                        "issued": {"date-parts": [[2023]]},
                        "container-title": ["Soil Physics Journal"],
                    }
                },
            )
        return httpx.Response(404)

    with httpx.Client(transport=httpx.MockTransport(handler)) as client:
        refs = harvest_references(
            query="soil bulk density, particle density, soil porosity",
            min_sources=5,
            max_sources=6,
            max_age_years=10,
            reference_year=2026,
            client=client,
            deep_read_oa=False,
        )
    assert len(refs) == 6
    assert sum(1 for r in refs if r.language == "id") == 2
    assert all(r.relevance_score > 0 for r in refs)
    assert all(r.key_findings for r in refs)


def test_web_deep_read_toggle_and_evidence_fields(monkeypatch):
    seen_flags: list[bool] = []
    fake_refs = assign_in_text_keys(
        [
            AcademicReference(
                title=f"Deep Soil Study {i}",
                authors=[Author(family=f"Peneliti{i}", given="Budi")],
                year=2021 + i,
                journal="Geoderma",
                doi=f"10.1016/j.geo.202{i}.0{i}",
                url=f"https://doi.org/10.1016/j.geo.202{i}.0{i}",
                abstract="Soil bulk density was 1.35 g/cm3 and porosity was 49% across mineral horizons.",
                verified_doi=True,
                language="id" if i <= 2 else "en",
                discovery_method="snowball" if i == 3 else "search",
                evidence_level="full_text_oa" if i == 1 else "abstract",
                full_text_excerpt="Results showed bulk density 1.35 g/cm3 and porosity 49% (p < 0.05)." if i == 1 else "",
                key_findings="Bulk density 1.35 g/cm3 and porosity 49% (p < 0.05).",
                relevance_score=88.5 - i,
            )
            for i in range(1, 6)
        ]
    )

    def _fake_harvest(**kwargs):
        seen_flags.append(bool(kwargs.get("deep_read_oa", True)))
        return list(fake_refs)

    monkeypatch.setattr("src.web.app.harvest_references", _fake_harvest)
    monkeypatch.setattr("src.drafter.synthesizer.harvest_references", _fake_harvest)

    client = TestClient(app)
    r_prev = client.post(
        "/api/harvest-preview",
        json={"query": "soil bulk density", "deep_read_oa": False},
    )
    assert r_prev.status_code == 200
    assert seen_flags[-1] is False
    assert r_prev.json()["references"][0]["evidence_level"] in ("full_text_oa", "abstract")

    r_gen = client.post(
        "/api/generate",
        data={
            "template_stem": "FORMAT_FISTAN",
            "judul_laporan": "UJI DEEP RESEARCH",
            "deep_read_oa": "true",
            "llm_provider": "fallback",
        },
    )
    assert r_gen.status_code == 200
    assert seen_flags[-1] is True
    gen_data = r_gen.json()
    assert gen_data["citation_sync"]["synced"] is True
    assert gen_data["docx_verification"]["passed"] is True
    assert gen_data["docx_verification"]["txbx_count"] == 0

    out_path = BASE_DIR / "outputs" / gen_data["output_filename"]
    try:
        assert verify_pure_docx(out_path, is_template=False).passed is True
    finally:
        if out_path.exists():
            out_path.unlink()
