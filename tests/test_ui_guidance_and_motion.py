"""Tests for DraftLab UI interactive guidance, calm idle motion, accessibility, and ID preservation."""

import re

from fastapi.testclient import TestClient

from src.web.app import app


def test_homepage_guidance_stepper_tour_tooltips_presets_and_preserved_ids():
    client = TestClient(app)
    res = client.get("/")
    assert res.status_code == 200
    html = res.text

    # Zero legacy branding anywhere in rendered HTML
    assert "biu" not in html.lower()
    assert "DraftLab" in html

    # Interactive Guided Tour ("Panduan Interaktif") button + 4-step spotlight overlay
    assert 'id="btnStartTour"' in html
    assert "Panduan Interaktif" in html
    for tour_id in (
        "tourOverlay",
        "tourSpotlight",
        "tourCard",
        "tourStepCounter",
        "tourPrev",
        "tourNext",
        "tourClose",
    ):
        assert f'id="{tour_id}"' in html
    assert "Sebelumnya" in html
    assert "Lanjut" in html
    assert "ArrowRight" in html
    assert "Escape" in html

    # Live 4-Step Readiness Stepper + A4 live readiness pill
    assert 'id="readinessStepper"' in html
    for step_label in ("Format PDF", "Data Hasil", "Metode", "Identitas"):
        assert step_label in html
    for step_key in ("format", "data", "methods", "identity"):
        assert f'data-step="{step_key}"' in html
    assert 'id="a4ReadyPill"' in html
    assert 'class="a4-draft-lines"' in html

    # Contextual Inline Help Tooltips (? buttons + accessible popovers)
    help_tips = re.findall(r'class="help-tip"', html)
    assert len(help_tips) >= 5
    assert 'class="help-popover"' in html
    assert 'role="tooltip"' in html

    # 1-Click Sample Preset & Reset helper
    assert 'id="btnPresetSample"' in html
    assert 'id="btnPresetReset"' in html
    assert "Isi contoh data" in html
    assert ">Reset<" in html

    # Preserve all existing form field IDs and controls
    preserved_ids = [
        "draftForm",
        "pillFree",
        "pillGemini",
        "quick_gemini_key",
        "api_key",
        "template_stem",
        "pdf_file",
        "judul_laporan",
        "photo_file",
        "correctionTable",
        "data_pengamatan",
        "nama",
        "nim",
        "kelompok",
        "methods_file",
        "bahan_custom",
        "alat_custom",
        "waktu_tempat_custom",
        "prosedur_custom",
        "deep_read_oa",
        "btnGenerate",
    ]
    for fid in preserved_ids:
        assert f'id="{fid}"' in html, f"Missing preserved element ID: {fid}"


def test_stylesheet_idle_animations_reduced_motion_and_mobile_rules():
    client = TestClient(app)
    res = client.get("/static/style.css")
    assert res.status_code == 200
    css = res.text

    # Zero legacy branding in CSS comments or class names
    assert "biu" not in css.lower()

    # GPU-composited calm idle animations & staggered entrance
    for kf in (
        "@keyframes fadeRise",
        "@keyframes sheetFloat",
        "@keyframes statusRing",
        "@keyframes draftLineBreathe",
        "@keyframes pipeShimmer",
    ):
        assert kf in css, f"Missing keyframe animation: {kf}"

    # Reduced motion accessibility safeguard
    assert "@media (prefers-reduced-motion: reduce)" in css

    # Mobile readability & touch targets preserved (>= 16px inputs, >= 44px touch targets)
    assert "clamp(" in css
    assert "font-size: 16px;" in css
    assert "min-height: 44px;" in css

    # Guidance & drafting-board styles present
    assert ".a4-stage" in css
    assert ".readiness-bar" in css
    assert ".help-popover" in css
    assert ".tour-overlay" in css
    assert ".tour-card" in css
