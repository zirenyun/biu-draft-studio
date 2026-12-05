"""Tests for photo observation scanner, confidence scoring, simplified BYOK, and mobile CSS."""

import io
import json

from fastapi.testclient import TestClient
from PIL import Image, ImageDraw

from src.drafter.synthesizer import parse_soil_observations
from src.drafter.vision_ocr import analyze_image_quality, scan_observation_photo
from src.web.app import app


def _make_sharp_table_png() -> bytes:
    img = Image.new("RGB", (900, 600), "white")
    draw = ImageDraw.Draw(img)
    for y in range(60, 520, 60):
        draw.line([(40, y), (860, y)], fill="black", width=3)
    for x in range(40, 880, 140):
        draw.line([(x, 60), (x, 480)], fill="black", width=3)
    draw.rectangle([70, 80, 200, 105], fill="black")
    draw.rectangle([220, 80, 320, 105], fill="black")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _make_dark_blurry_png() -> bytes:
    img = Image.new("RGB", (200, 150), (15, 15, 15))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def test_analyze_image_quality_detects_sharp_vs_dark_blurry():
    sharp_q = analyze_image_quality(_make_sharp_table_png())
    assert sharp_q["width"] == 900
    assert sharp_q["blur_warning"] is False
    assert sharp_q["clarity_score"] >= 45.0

    blur_q = analyze_image_quality(_make_dark_blurry_png())
    assert blur_q["blur_warning"] is True
    assert len(blur_q["issues"]) >= 2


def test_scan_observation_photo_with_mocked_vision_returns_confidence_and_csv(monkeypatch):
    mock_json = json.dumps(
        {
            "rows": [
                {
                    "jenis_tanah": {"value": "Tanah mineral kasar", "confidence": 0.96},
                    "bd": {"value": "1.48", "confidence": 0.92},
                    "pd": {"value": "2.65", "confidence": 0.45},
                    "ks": {"value": "8.4", "confidence": 0.88},
                },
                {
                    "jenis_tanah": {"value": "Tanah gambut", "confidence": 0.91},
                    "bd": {"value": "0.22", "confidence": 0.55},
                    "pd": {"value": "1.45", "confidence": 0.50},
                    "von_post": {"value": "H4", "confidence": 0.89},
                },
            ],
            "notes": "Sebagian angka PD buram.",
        }
    )
    monkeypatch.setattr("src.drafter.vision_ocr._call_vision_llm", lambda b64, cfg: mock_json)

    res = scan_observation_photo(
        _make_sharp_table_png(),
        llm_provider="gemini",
        api_key="AIzaMockVisionKey1234567890",
    )
    assert res["mode"] == "vision_gemini"
    assert res["low_confidence_cells"] == 3
    assert res["needs_retake"] is True
    assert "BD" in res["formatted_csv"] or "bd" in res["formatted_csv"]

    parsed = parse_soil_observations(res["formatted_csv"])
    assert len(parsed) == 2
    assert parsed[0]["bd"] == "1.48"
    assert parsed[0]["porositas"] == "44.15"
    assert parsed[1]["kematangan_von_post"] == "Hemik"


def test_api_scan_photo_keyless_manual_assist_and_zero_plaintext(isolated_moderation_store):
    client = TestClient(app)
    res = client.post(
        "/api/scan-photo",
        files={"photo_file": ("catatan.png", _make_sharp_table_png(), "image/png")},
        data={"llm_provider": "fallback"},
    )
    assert res.status_code == 200
    data = res.json()
    assert data["mode"] == "manual_assist"
    assert data["overall_confidence"] >= 45.0
    assert len(data["rows"]) == 3
    assert len(data["columns"]) >= 10
    acts = isolated_moderation_store.list_recent_activity(limit=5)
    assert acts[0]["endpoint"] == "/api/scan-photo"
    assert acts[0]["status"] == "success"


def test_ui_has_simplified_byok_photo_scanner_and_mobile_css():
    client = TestClient(app)
    r_home = client.get("/")
    assert r_home.status_code == 200
    assert "Gratis Langsung" in r_home.text
    assert "Pakai AI Gemini" in r_home.text
    assert 'id="photo_file"' in r_home.text
    assert 'capture="environment"' in r_home.text
    assert 'id="correctionTable"' in r_home.text
    assert "biu" not in r_home.text.lower()

    r_css = client.get("/static/style.css")
    assert r_css.status_code == 200
    assert "clamp(" in r_css.text
    assert "font-size: 16px;" in r_css.text
    assert "min-height: 44px;" in r_css.text
