"""Tests for organic Indonesian student academic prose, anti-AI-slop rules, and citation sync."""

from __future__ import annotations

import json
from pathlib import Path
from unittest.mock import patch

from src.citation_live import AcademicReference, Author, assign_in_text_keys, verify_citation_sync
from src.drafter.llm_client import LLMConfig
from src.drafter.methods_builder import build_methods_context
from src.drafter.synthesizer import (
    BANNED_AI_CLICHES,
    DraftRequest,
    _synthesize_structured_fallback,
    _synthesize_with_llm,
    humanize_academic_prose,
)

BASE_DIR = Path(__file__).resolve().parents[1]
FISTAN_JINJA = BASE_DIR / "templates_out" / "FORMAT_FISTAN_JINJA.docx"


def _make_refs(count: int = 7) -> list[AcademicReference]:
    journals = [
        "Geoderma",
        "Soil and Tillage Research",
        "Catena",
        "Jurnal Tanah Tropika",
        "European Journal of Soil Science",
        "Soil Science Society of America Journal",
        "Mires and Peat",
    ]
    refs = [
        AcademicReference(
            title=f"Dinamika Sifat Fisik Tanah Mineral dan Gambut Tropis Studi {i}",
            authors=[Author(family=f"Nugroho{i}", given="Raka"), Author(family="Wijaya", given="Sinta")],
            year=2019 + i,
            journal=journals[(i - 1) % len(journals)],
            volume=str(310 + i),
            issue="1",
            pages="12-24",
            doi=f"10.1016/j.soil.202{i % 6}.000{i}",
            url=f"https://doi.org/10.1016/j.soil.202{i % 6}.000{i}",
            abstract=(
                f"Bulk density, particle density, and total porosity were measured across horizon {i} "
                "of coarse mineral, medium mineral, and tropical peat soils. Higher organic matter content "
                "lowered bulk density while improving macropore continuity and water retention at field capacity."
            ),
            key_findings=f"Bulk density decreased by {10 + i}% when organic matter increased.",
            verified_doi=True,
        )
        for i in range(1, count + 1)
    ]
    return assign_in_text_keys(refs)


def test_llm_synthesis_uses_organic_student_prompt_and_natural_temperature():
    refs = _make_refs(5)
    req = DraftRequest(
        template_jinja_path=str(FISTAN_JINJA),
        data_pengamatan="Tanah mineral kasar: BD 1.48, PD 2.65, Porositas 44.15; Tanah gambut: BD 0.22, PD 1.45",
    )
    cfg = LLMConfig(provider="gemini", api_key="AIzaDummyOrganicTestKey1234567890", model="gemini-2.5-flash")

    # Intentionally include AI cliches & em-dash pairs in mocked LLM response to verify post-processing
    mock_payload = {
        "latar_belakang_paragraphs": [
            (
                f"Tidak dapat dipungkiri bahwa sifat fisik tanah—terutama porositas dan kerapatan isi—sangat "
                f"krusial bagi pertumbuhan akar di era modern {refs[0].in_text_key}."
            ),
            f"Pengamatan lapangan melengkapi data laboratorium agar hasil lebih akurat {refs[1].in_text_key}.",
        ],
        "tinjauan_pustaka_paragraphs": [
            (
                f"Dalam konteks ini, hasil pengukuran {refs[0].in_text_key} dan {refs[1].in_text_key} "
                f"menunjukkan hubungan erat antara bahan organik dan bobot isi."
            ),
            (
                f"Penting untuk dicatat bahwa kajian {refs[2].in_text_key}, {refs[3].in_text_key}, dan "
                f"{refs[4].in_text_key} menegaskan peran tekstur tanah."
            ),
        ],
        "pembahasan_paragraphs": [
            (
                f"Pada akhirnya, secara keseluruhan dapat disimpulkan bahwa BD 1.48 g/cm3 pada tanah mineral "
                f"kasar lebih padat dibanding gambut 0.22 g/cm3 {refs[0].in_text_key}."
            ),
        ],
        "kesimpulan_list": [
            f"Alat ukur laboratorium tak tergantikan dalam menetapkan BD 1.48 g/cm3 {refs[1].in_text_key}."
        ],
        "saran_text": "Pada akhirnya, penimbangan sampel perlu dilakukan teliti.",
    }

    with patch("src.drafter.synthesizer.generate_text", return_value=json.dumps(mock_payload)) as mock_gen:
        sections = _synthesize_with_llm(req, refs, cfg)

    assert mock_gen.called
    kwargs = mock_gen.call_args.kwargs
    sys_prompt = kwargs["system_prompt"]
    temp = kwargs["temperature"]

    # Temperature must be natural prose range (>= 0.6)
    assert temp >= 0.6
    # System prompt must define organic student persona, burstiness, verbatim citation key, and anti-cliche bans
    low_sys = sys_prompt.lower()
    assert "mahasiswa" in low_sys
    assert "ilmu tanah" in low_sys
    assert "burstiness" in low_sys or "8-14" in low_sys
    assert "in_text_key" in sys_prompt
    for banned in (
        "tidak dapat dipungkiri",
        "di era modern",
        "sangat krusial",
        "tak tergantikan",
        "pada akhirnya,",
        "penting untuk dicatat",
        "dalam konteks ini,",
        "secara keseluruhan dapat disimpulkan",
    ):
        assert banned in low_sys

    # Post-processing must strip AI cliches & em-dashes while preserving citations and numbers
    all_prose = (
        sections["latar_belakang_paragraphs"]
        + sections["tinjauan_pustaka_paragraphs"]
        + sections["pembahasan_paragraphs"]
        + sections["kesimpulan_list"]
        + [sections["saran_text"]]
    )
    combined = "\n".join(all_prose)
    combined_low = combined.lower()
    for cliche in BANNED_AI_CLICHES:
        assert cliche not in combined_low
    assert "—" not in combined
    assert "1.48 g/cm3" in combined
    assert "0.22 g/cm3" in combined

    sync_report = verify_citation_sync(all_prose, refs)
    assert sync_report.synced is True
    assert sync_report.uncited_refs == []
    assert sync_report.orphan_citations == []


def test_methods_llm_keeps_low_temperature_and_natural_lab_manual_style():
    fake_json = json.dumps(
        {
            "bahan_list": ["Tanah mineral kasar"],
            "alat_list": ["Ring sampel kuningan"],
            "waktu_tempat_lapangan": "Praktikum lapangan dilaksanakan di Cindai Alus.",
            "waktu_tempat_lab": "Praktikum laboratorium dilaksanakan di Lab Fisika Tanah.",
            "prosedur_sections": [
                {
                    "heading": "Prosedur kerja analisis penetapan kerapatan isi tanah (bulk density)",
                    "intro": "",
                    "steps": ["Timbang ring sampel kosong terlebih dahulu."],
                }
            ],
        }
    )
    cfg = LLMConfig(provider="gemini", api_key="AIzaDummyMethodsKey1234567890", model="gemini-2.5-flash")
    with patch("src.drafter.methods_builder.generate_text", return_value=fake_json) as mock_gen:
        build_methods_context(
            prosedur_custom="Prosedur uji BD\n1. Timbang ring kosong.",
            judul_laporan="Uji Prosedur",
            llm_config=cfg,
        )

    assert mock_gen.called
    kwargs = mock_gen.call_args.kwargs
    assert kwargs["temperature"] <= 0.25
    low_sys = kwargs["system_prompt"].lower()
    assert "penuntun praktikum" in low_sys
    assert "pasif" in low_sys or "instruktif" in low_sys


def test_humanize_academic_prose_strips_cliches_and_em_dashes_preserving_citations_and_numbers():
    raw = (
        "Tidak dapat dipungkiri bahwa di era modern, nilai porositas—yang dihitung dari BD 1.48 g/cm3 "
        "dan PD 2.65 g/cm3—sangat krusial bagi akar (Nugroho1 dan Wijaya, 2020). "
        "Pada akhirnya, penting untuk dicatat bahwa metode pipet tak tergantikan (Rahman et al., 2022a). "
        "Dalam konteks ini, secara keseluruhan dapat disimpulkan bahwa kadar air kapasitas lapang 29.4% "
        "dan bobot jenis padatan 1,3–1,5 g/cm3 pada skala von Post H4 tergolong sesuai (Sari, 2023)."
    )
    cleaned = humanize_academic_prose(raw)
    low = cleaned.lower()

    for cliche in BANNED_AI_CLICHES:
        assert cliche not in low, f"Cliché still present: {cliche}"
    assert "—" not in cleaned
    assert "krusial" not in low

    # Exact citations must remain 100% intact
    assert "(Nugroho1 dan Wijaya, 2020)" in cleaned
    assert "(Rahman et al., 2022a)" in cleaned
    assert "(Sari, 2023)" in cleaned

    # Numeric observation values and numeric en-dash ranges must remain intact
    assert "1.48 g/cm3" in cleaned
    assert "2.65 g/cm3" in cleaned
    assert "29.4%" in cleaned
    assert "1,3–1,5 g/cm3" in cleaned
    assert "von Post H4" in cleaned


def test_fallback_synthesis_has_varied_reference_openers_no_cliches_word_budgets_and_citation_sync():
    refs = _make_refs(7)
    obs = (
        "Tanah mineral kasar: BD 1.48, PD 2.65, KA lapang 18.2, Kapasitas lapang 29.4, "
        "Pasir 68, Debu 20, Liat 12, Ks 8.4; "
        "Tanah gambut: BD 0.22, PD 1.45, von Post H4, Kadar serat 68, Kadar abu 7.5"
    )
    req = DraftRequest(
        template_jinja_path=str(FISTAN_JINJA),
        data_pengamatan=obs,
        min_pendahuluan_pages=2,
        min_tinjauan_pages=3,
    )
    sections = _synthesize_structured_fallback(req, refs)

    # 1. Word-count budgets met
    pend_words = sum(len(p.split()) for p in sections["latar_belakang_paragraphs"])
    tinj_words = sum(len(p.split()) for p in sections["tinjauan_pustaka_paragraphs"])
    assert pend_words >= 720, f"Pendahuluan too short: {pend_words} words"
    assert tinj_words >= 1100, f"Tinjauan Pustaka too short: {tinj_words} words"

    # 2. Reference paragraphs in Tinjauan Pustaka (indices 1..7) must have varied non-repetitive openings
    ref_paras = sections["tinjauan_pustaka_paragraphs"][1 : 1 + len(refs)]
    assert len(ref_paras) == len(refs)
    openers = [" ".join(p.split()[:4]).lower() for p in ref_paras]
    assert len(set(openers)) == len(refs), f"Repetitive reference openers found: {openers}"
    for p in ref_paras:
        assert not p.startswith("Penelitian yang dipublikasikan dalam")

    # 3. Zero banned AI cliches, zero em-dashes, and zero "BIU" brand strings across all prose
    all_prose = (
        sections["latar_belakang_paragraphs"]
        + sections["tinjauan_pustaka_paragraphs"]
        + sections["pembahasan_paragraphs"]
        + sections["kesimpulan_list"]
        + [sections["saran_text"]]
    )
    combined = "\n".join(all_prose)
    combined_low = combined.lower()
    for cliche in BANNED_AI_CLICHES:
        assert cliche not in combined_low, f"Found banned cliche '{cliche}' in fallback prose"
    assert "—" not in combined
    assert "krusial" not in combined_low
    assert "biu" not in combined_low

    # 4. Extended soil parameters preserved in Pembahasan and Kesimpulan
    pemb_joined = "\n".join(sections["pembahasan_paragraphs"])
    assert "Lempung Berpasir" in pemb_joined
    assert "8.4 cm/jam" in pemb_joined
    assert "von Post H4" in pemb_joined
    assert "kapasitas lapang 29.4%" in pemb_joined

    # 5. Strict 100% citation sync
    sync_report = verify_citation_sync(all_prose, refs)
    assert sync_report.synced is True
    assert sync_report.cited_count == len(refs)
    assert sync_report.uncited_refs == []
    assert sync_report.orphan_citations == []
