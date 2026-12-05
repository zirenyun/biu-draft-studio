"""Tests for OpenAlex abstract reconstruction, Crossref verification, formatting & citation sync."""

import httpx

from src.citation_live import (
    AcademicReference,
    Author,
    assign_in_text_keys,
    format_bibliography_parts,
    harvest_references,
    reconstruct_openalex_abstract,
    verify_citation_sync,
)


def test_reconstruct_openalex_abstract_strips_jats_and_orders_tokens():
    inv = {"<jats:p>Soil": [0], "bulk": [1], "density": [2], "affects": [3], "porosity.</jats:p>": [4]}
    text = reconstruct_openalex_abstract(inv)
    assert text == "Soil bulk density affects porosity."


def test_assign_in_text_keys_sorts_and_disambiguates_collisions():
    refs = [
        AcademicReference(
            title="Study B on porosity",
            authors=[Author(family="Zul", given="Ahmad")],
            year=2022,
            journal="Soil Journal",
            doi="10.1000/b",
        ),
        AcademicReference(
            title="Study A1 on bulk density",
            authors=[Author(family="Abdel", given="Mona")],
            year=2022,
            journal="Soil Journal",
            doi="10.1000/a1",
        ),
        AcademicReference(
            title="Study A2 on particle density",
            authors=[Author(family="Abdel", given="Mona")],
            year=2022,
            journal="Soil Journal",
            doi="10.1000/a2",
        ),
    ]
    sorted_refs = assign_in_text_keys(refs)
    assert [r.in_text_key for r in sorted_refs] == [
        "(Abdel, 2022a)",
        "(Abdel, 2022b)",
        "(Zul, 2022)",
    ]
    parts = format_bibliography_parts(sorted_refs[0])
    assert "Abdel, M. 2022a." in parts["prefix"]
    assert parts["italic_part"] == "Soil Journal"


def test_verify_citation_sync_catches_uncited_and_orphan():
    refs = assign_in_text_keys(
        [
            AcademicReference(title="T1", authors=[Author(family="Budi", given="A.")], year=2021, journal="J1", doi="10.1/1"),
            AcademicReference(title="T2", authors=[Author(family="Sari", given="D.")], year=2023, journal="J2", doi="10.1/2"),
        ]
    )
    ok = verify_citation_sync(["Tanah subur (Budi, 2021) dan (Sari, 2023)."], refs)
    assert ok.synced is True

    bad = verify_citation_sync(["Tanah subur (Budi, 2021) dan (Fiktif, 2020)."], refs)
    assert bad.synced is False
    assert "(Sari, 2023)" in bad.uncited_refs
    assert "(Fiktif, 2020)" in bad.orphan_citations


def test_harvest_references_mocked_openalex_and_crossref():
    def handler(request: httpx.Request) -> httpx.Response:
        if "api.openalex.org" in str(request.url):
            return httpx.Response(
                200,
                json={
                    "results": [
                        {
                            "doi": f"https://doi.org/10.1016/mock.{i}",
                            "title": f"Soil Bulk Density Study {i}",
                            "publication_year": 2020 + (i % 5),
                            "cited_by_count": 10 + i,
                            "abstract_inverted_index": {
                                word: [pos]
                                for pos, word in enumerate(
                                    f"This study measured soil bulk density and particle density across {i} agricultural plots with clear porosity relationships.".split()
                                )
                            },
                            "authorships": [{"author": {"display_name": f"Author{i} Tester"}}],
                            "primary_location": {"source": {"display_name": "Geoderma"}},
                            "biblio": {"volume": "400", "issue": "1", "first_page": "10", "last_page": "20"},
                        }
                        for i in range(1, 7)
                    ]
                },
            )
        if "api.crossref.org" in str(request.url):
            idx = str(request.url).split(".")[-1]
            return httpx.Response(
                200,
                json={
                    "message": {
                        "title": [f"Soil Bulk Density Study {idx}"],
                        "container-title": ["Geoderma &amp; Soil Physics"],
                        "volume": "400",
                        "issue": "1",
                        "page": "10-20",
                        "author": [{"family": f"Tester{idx}", "given": "Alex"}],
                        "issued": {"date-parts": [[2022]]},
                    }
                },
            )
        return httpx.Response(404)

    transport = httpx.MockTransport(handler)
    with httpx.Client(transport=transport) as client:
        refs = harvest_references(
            query="soil bulk density",
            min_sources=5,
            max_sources=6,
            max_age_years=10,
            reference_year=2026,
            client=client,
        )
    assert len(refs) >= 5
    assert all(r.verified_doi for r in refs)
    assert all(r.journal == "Geoderma & Soil Physics" for r in refs)
