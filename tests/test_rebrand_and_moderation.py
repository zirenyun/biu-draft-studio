"""Tests for DraftLab rebrand, Gemini onboarding, zero-plaintext key moderation, rate limit, and /admin controls."""

from pathlib import Path

from fastapi.testclient import TestClient

from src.citation_live import AcademicReference, Author, assign_in_text_keys
from src.web.app import app

BASE_DIR = Path(__file__).resolve().parents[1]
SAMPLE_PDF = BASE_DIR / "samples" / "FORMAT LAPORAN AKHIR FISTAN.pdf"


def _fake_refs() -> list[AcademicReference]:
    refs = [
        AcademicReference(
            title=f"Soil Physical Properties Study {i}",
            authors=[Author(family=f"Researcher{i}", given="Dian")],
            year=2021 + (i % 4),
            journal="Geoderma",
            volume="410",
            issue="1",
            pages="1-12",
            doi=f"10.1016/j.geoderma.2022.0{i}",
            url=f"https://doi.org/10.1016/j.geoderma.2022.0{i}",
            abstract="Soil bulk density, particle density, and porosity govern water retention and aeration.",
            verified_doi=True,
        )
        for i in range(1, 6)
    ]
    return assign_in_text_keys(refs)


def test_rebrand_removes_biu_and_includes_gemini_guide():
    client = TestClient(app)

    r_health = client.get("/health")
    assert r_health.status_code == 200
    h_json = r_health.json()
    assert h_json["app"] == "draftlab"
    assert "biu" not in h_json["app"].lower()

    r_home = client.get("/")
    assert r_home.status_code == 200
    assert "DraftLab" in r_home.text
    assert "https://aistudio.google.com/apikey" in r_home.text
    assert "biu" not in r_home.text.lower()

    r_admin = client.get("/admin")
    assert r_admin.status_code == 200
    assert "DraftLab Admin" in r_admin.text
    assert "biu" not in r_admin.text.lower()


def test_api_key_zero_plaintext_and_opt_in_fernet_decrypt(monkeypatch, isolated_moderation_store):
    refs = _fake_refs()
    monkeypatch.setenv("ADMIN_SECRET", "super-admin-secret")
    monkeypatch.setenv("MODERATION_HMAC_SECRET", "hmac-salt-123")
    monkeypatch.setattr("src.drafter.synthesizer.harvest_references", lambda **kwargs: list(refs))
    monkeypatch.setattr(
        "src.drafter.synthesizer._synthesize_with_llm",
        lambda req, refs_list, cfg: __import__("src.drafter.synthesizer", fromlist=["_synthesize_structured_fallback"])._synthesize_structured_fallback(req, refs_list),
    )

    client = TestClient(app)

    key_no_consent = "AIzaSyNoConsentSecretKey99998888"
    key_with_consent = "AIzaSyWithConsentKey11112222"

    # 1. Request WITHOUT consent: only masked + HMAC stored, decrypt forbidden
    r1 = client.post(
        "/api/generate",
        data={
            "template_stem": "FORMAT_FISTAN",
            "judul_laporan": "TEST NO CONSENT",
            "llm_provider": "gemini",
            "api_key": key_no_consent,
            "consent_key_backup": "false",
        },
    )
    assert r1.status_code == 200

    # 2. Request WITH explicit opt-in consent: Fernet-encrypted backup stored, still zero plaintext in DB
    r2 = client.post(
        "/api/generate",
        data={
            "template_stem": "FORMAT_FISTAN",
            "judul_laporan": "TEST WITH CONSENT",
            "llm_provider": "gemini",
            "api_key": key_with_consent,
            "consent_key_backup": "true",
        },
    )
    assert r2.status_code == 200

    # Clean up generated docx outputs
    for r in (r1.json(), r2.json()):
        p = BASE_DIR / "outputs" / r["output_filename"]
        if p.exists():
            p.unlink()

    # Verify ZERO plaintext keys in raw SQLite DB file bytes
    raw_db_bytes = isolated_moderation_store.db_path.read_bytes()
    assert key_no_consent.encode("utf-8") not in raw_db_bytes
    assert key_with_consent.encode("utf-8") not in raw_db_bytes

    # Verify /admin/api/overview requires ADMIN_SECRET
    assert client.get("/admin/api/overview").status_code == 401
    ov = client.get("/admin/api/overview", headers={"X-Admin-Secret": "super-admin-secret"})
    assert ov.status_code == 200
    acts = ov.json()["activities"]
    assert len(acts) == 2

    consented_row = next(a for a in acts if a["key_masked"] == "AIza...2222")
    nonconsented_row = next(a for a in acts if a["key_masked"] == "AIza...8888")
    assert consented_row["can_decrypt"] is True
    assert nonconsented_row["can_decrypt"] is False
    assert len(consented_row["key_fingerprint"]) == 64

    # Decrypt fails 403 for non-consented row, succeeds for consented row
    d_fail = client.post(
        "/admin/api/decrypt-key",
        json={"log_id": nonconsented_row["id"]},
        headers={"X-Admin-Secret": "super-admin-secret"},
    )
    assert d_fail.status_code == 403

    d_ok = client.post(
        "/admin/api/decrypt-key",
        json={"log_id": consented_row["id"]},
        headers={"X-Admin-Secret": "super-admin-secret"},
    )
    assert d_ok.status_code == 200
    assert d_ok.json()["decrypted_key"] == key_with_consent


def test_rate_limit_and_admin_block_unblock_and_fallback_toggle(monkeypatch):
    refs = _fake_refs()
    monkeypatch.setenv("ADMIN_SECRET", "admin-secret-xyz")
    monkeypatch.setenv("RATE_LIMIT_MAX", "2")
    monkeypatch.setenv("RATE_LIMIT_WINDOW_SECONDS", "600")
    monkeypatch.setattr("src.web.app.harvest_references", lambda **kwargs: list(refs))
    monkeypatch.setattr("src.drafter.synthesizer.harvest_references", lambda **kwargs: list(refs))

    client = TestClient(app)

    # 1. Rate limit triggers 429 on 3rd request from same IP
    assert client.post("/api/harvest-preview", json={"query": "soil bulk density"}).status_code == 200
    assert client.post("/api/harvest-preview", json={"query": "soil porosity"}).status_code == 200
    r_limited = client.post("/api/harvest-preview", json={"query": "particle density"})
    assert r_limited.status_code == 429

    # 2. Admin blocks that IP -> subsequent requests return 403 across endpoints
    ov = client.get("/admin/api/overview", headers={"X-Admin-Secret": "admin-secret-xyz"}).json()
    client_ip = ov["activities"][0]["ip_address"]
    r_blk = client.post(
        "/admin/api/rules",
        json={"target_type": "ip", "target_value": client_ip, "action": "block", "reason": "Spam test"},
        headers={"X-Admin-Secret": "admin-secret-xyz"},
    )
    assert r_blk.status_code == 200
    assert client.post("/api/harvest-preview", json={"query": "soil"}).status_code == 403
    assert client.post("/api/generate", data={"template_stem": "FORMAT_FISTAN"}).status_code == 403
    with SAMPLE_PDF.open("rb") as fh:
        assert client.post(
            "/api/deconstruct",
            files={"pdf_file": ("FORMAT.pdf", fh, "application/pdf")},
        ).status_code == 403

    # 3. Unblock + relax rate limit -> requests work again
    monkeypatch.setenv("RATE_LIMIT_MAX", "20")
    assert client.post(
        "/admin/api/rules",
        json={"target_type": "ip", "target_value": client_ip, "action": "unblock"},
        headers={"X-Admin-Secret": "admin-secret-xyz"},
    ).status_code == 200
    assert client.post("/api/harvest-preview", json={"query": "soil"}).status_code == 200

    # 4. Toggle fallback_enabled=False -> keyless /api/generate returns 503
    r_tog = client.post(
        "/admin/api/settings",
        json={"fallback_enabled": False, "server_key_enabled": False},
        headers={"X-Admin-Secret": "admin-secret-xyz"},
    )
    assert r_tog.status_code == 200
    assert r_tog.json()["settings"]["fallback_enabled"] is False
    r_disabled = client.post(
        "/api/generate",
        data={"template_stem": "FORMAT_FISTAN", "llm_provider": "fallback"},
    )
    assert r_disabled.status_code == 503
