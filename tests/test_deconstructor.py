"""Unit & integration tests for the PDF Pure Template Engine."""

from pathlib import Path

from src.deconstructor import deconstruct_pdf_to_templates, profile_pdf, verify_pure_docx

BASE_DIR = Path(__file__).resolve().parents[1]
SAMPLE_PDF = BASE_DIR / "samples" / "FORMAT LAPORAN AKHIR FISTAN.pdf"


def test_profile_fistan_detects_anomalies_rules_and_logo(tmp_path):
    profile = profile_pdf(SAMPLE_PDF, assets_dir=tmp_path / "assets", slug_override="TEST_FISTAN")
    assert profile.mode == "fistan_academic"
    assert profile.total_pages == 12
    assert len(profile.paper_anomalies) == 2  # Pages 7 & 8 Letter anomaly
    assert profile.catatan_tambahan_stripped is True
    assert profile.stripped_callout_count >= 10
    assert profile.rules.margin_left_cm == 4.0
    assert profile.rules.margin_top_cm == 3.0
    assert profile.rules.min_pendahuluan_pages == 2
    assert profile.rules.min_tinjauan_pages == 3
    assert profile.rules.min_references == 5
    assert profile.rules.max_reference_age_years == 10
    assert len(profile.table_specs) == 14
    assert profile.logo is not None
    assert Path(profile.logo.path).exists()
    assert profile.logo.width_cm == 4.0
    assert profile.logo.height_cm == 4.0


def test_deconstruct_produces_pure_human_and_jinja_docx(tmp_path):
    res = deconstruct_pdf_to_templates(
        pdf_path=SAMPLE_PDF,
        out_dir=tmp_path / "tpl",
        assets_dir=tmp_path / "assets",
        stem_override="TEST_FISTAN",
    )
    for report in (res.human_verification, res.jinja_verification):
        assert report.passed is True
        assert report.txbx_count == 0
        assert report.anchor_count == 0
        assert report.vml_shape_count == 0
        assert report.frame_pr_count == 0
        assert report.inline_image_count == 1
        assert report.native_table_count == 16
        assert report.leaked_callouts == []
        assert len(report.sections_audit) == 3
        assert all(s.is_a4_4333 for s in report.sections_audit)
        assert [s.page_num_fmt for s in report.sections_audit] == ["none", "lowerRoman", "decimal"]

    # Re-verify directly via verify_pure_docx
    direct = verify_pure_docx(Path(res.jinja_docx_path), is_template=True)
    assert direct.passed is True
