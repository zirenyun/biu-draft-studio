"""FastAPI web application for DraftLab: pure template deconstruction, live citations, .docx drafting & moderation."""

from __future__ import annotations

import hmac
import json
import os
import re
import time
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, File, Form, HTTPException, Query, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel

from src.citation_live.formatter import assign_in_text_keys, format_bibliography_parts
from src.citation_live.harvester import harvest_references
from src.deconstructor.slot_synthesizer import deconstruct_pdf_to_templates
from src.drafter.llm_client import resolve_llm_config
from src.drafter.methods_builder import extract_methods_from_upload
from src.drafter.synthesizer import DraftRequest, synthesize_draft
from src.drafter.vision_ocr import scan_observation_photo
from src.web.moderation import (
    ModerationStore,
    fingerprint_api_key,
    get_hmac_secret,
    mask_api_key,
)

BASE_DIR = Path(__file__).resolve().parents[2]
SAMPLES_DIR = BASE_DIR / "samples"
ASSETS_DIR = BASE_DIR / "assets"
TEMPLATES_OUT_DIR = BASE_DIR / "templates_out"
OUTPUTS_DIR = BASE_DIR / "outputs"
DATA_DIR = BASE_DIR / "data"

for _d in (SAMPLES_DIR, ASSETS_DIR, TEMPLATES_OUT_DIR, OUTPUTS_DIR, DATA_DIR):
    _d.mkdir(parents=True, exist_ok=True)

WEB_DIR = Path(__file__).resolve().parent
templates = Jinja2Templates(directory=str(WEB_DIR / "templates"))

app = FastAPI(title="DraftLab", version="1.2.0")
app.mount("/static", StaticFiles(directory=str(WEB_DIR / "static")), name="static")

DEFAULT_OUTPUT_MAX_AGE_SECONDS = 7200  # 2 hours
MODERATION_DB = DATA_DIR / "moderation.db"
moderation_store = ModerationStore(MODERATION_DB)


class HarvestPreviewRequest(BaseModel):
    query: str
    min_sources: int = 5
    max_age_years: int = 10
    deep_read_oa: bool = True


class AdminRuleRequest(BaseModel):
    target_type: str
    target_value: str
    action: str
    reason: str = ""


class AdminSettingsRequest(BaseModel):
    fallback_enabled: Optional[bool] = None
    server_key_enabled: Optional[bool] = None


class AdminDecryptRequest(BaseModel):
    log_id: int


def get_app_passcode() -> str:
    return os.getenv("APP_PASSCODE", "").strip()


def get_admin_secret() -> str:
    return os.getenv("ADMIN_SECRET", "").strip()


def get_rate_limit_config() -> tuple[int, int]:
    try:
        max_req = int(os.getenv("RATE_LIMIT_MAX", "10"))
    except ValueError:
        max_req = 10
    try:
        win_sec = int(os.getenv("RATE_LIMIT_WINDOW_SECONDS", "600"))
    except ValueError:
        win_sec = 600
    return max_req, win_sec


def get_client_ip(request: Request) -> str:
    fwd = request.headers.get("X-Forwarded-For", "").strip()
    if fwd:
        return fwd.split(",")[0].strip()
    if request.client and request.client.host:
        return request.client.host
    return "unknown"


def verify_passcode(
    request: Request,
    form_passcode: str = "",
    query_passcode: str = "",
) -> None:
    expected = get_app_passcode()
    if not expected:
        return
    provided = (
        request.headers.get("X-App-Passcode", "")
        or form_passcode
        or query_passcode
    ).strip()
    if not provided or not hmac.compare_digest(provided, expected):
        raise HTTPException(
            status_code=401,
            detail="Kode akses diperlukan atau tidak valid (APP_PASSCODE).",
        )


def verify_admin(request: Request) -> str:
    expected = get_admin_secret()
    if not expected:
        raise HTTPException(
            status_code=503,
            detail="ADMIN_SECRET belum dikonfigurasi pada environment server.",
        )
    provided = request.headers.get("X-Admin-Secret", "").strip()
    if not provided or not hmac.compare_digest(provided, expected):
        raise HTTPException(status_code=401, detail="ADMIN_SECRET tidak valid.")
    return expected


def enforce_moderation(
    request: Request,
    endpoint: str,
    raw_api_key: str = "",
    provider: str = "",
) -> tuple[str, str, str]:
    """Enforce blocklist and rate limit before running heavy endpoints."""
    ip = get_client_ip(request)
    hmac_sec = get_hmac_secret()
    key_masked = mask_api_key(raw_api_key)
    key_fp = fingerprint_api_key(raw_api_key, hmac_sec)

    blocked, reason = moderation_store.is_blocked(ip, key_fp)
    if blocked:
        moderation_store.record_activity(
            ip_address=ip,
            endpoint=endpoint,
            status="blocked",
            provider=provider,
            raw_api_key=raw_api_key,
            hmac_secret=hmac_sec,
            note=reason,
        )
        raise HTTPException(status_code=403, detail=f"Akses diblokir oleh moderasi: {reason}")

    max_req, win_sec = get_rate_limit_config()
    allowed, current_cnt = moderation_store.check_rate_limit(
        ip=ip,
        key_fingerprint=key_fp,
        max_requests=max_req,
        window_seconds=win_sec,
    )
    if not allowed:
        moderation_store.record_activity(
            ip_address=ip,
            endpoint=endpoint,
            status="rate_limited",
            provider=provider,
            raw_api_key=raw_api_key,
            hmac_secret=hmac_sec,
            note=f"Melebihi batas {max_req} permintaan/{win_sec}s (tercatat {current_cnt})",
        )
        raise HTTPException(
            status_code=429,
            detail=f"Batas laju tercapai ({max_req} permintaan per {win_sec // 60} menit). Silakan coba lagi nanti.",
        )
    return ip, key_masked, key_fp


def resolve_host_port(host: str | None = None, port: int | None = None) -> tuple[str, int]:
    """Resolve bind host and port for local dev, Docker (7860), and Railway ($PORT)."""
    env_port = os.getenv("PORT", "").strip()
    is_space = bool(os.getenv("SPACE_ID", "").strip())
    is_railway = bool(os.getenv("RAILWAY_ENVIRONMENT", "").strip() or os.getenv("RAILWAY_PROJECT_ID", "").strip())

    if port is not None:
        eff_port = int(port)
    elif env_port:
        eff_port = int(env_port)
    elif is_space:
        eff_port = 7860
    else:
        eff_port = 8080

    env_host = os.getenv("HOST", "").strip()
    if host:
        eff_host = host
    elif env_host:
        eff_host = env_host
    elif env_port or is_space or is_railway:
        eff_host = "0.0.0.0"
    else:
        eff_host = "127.0.0.1"

    return eff_host, eff_port


def cleanup_old_outputs(
    outputs_dir: Path = OUTPUTS_DIR,
    max_age_seconds: int = DEFAULT_OUTPUT_MAX_AGE_SECONDS,
    preserve_names: set[str] | None = None,
) -> int:
    """Delete generated .docx files older than max_age_seconds; return number removed."""
    if not outputs_dir.exists():
        return 0
    keep = preserve_names if preserve_names is not None else {"BENCHMARK_FISTAN_DRAFT.docx"}
    cutoff = time.time() - max_age_seconds
    removed = 0
    for fpath in outputs_dir.glob("*.docx"):
        if fpath.name in keep:
            continue
        try:
            if fpath.stat().st_mtime < cutoff:
                fpath.unlink()
                removed += 1
        except OSError:
            continue
    return removed


def _list_available_templates() -> list[dict]:
    items: list[dict] = []
    for prof_path in sorted(TEMPLATES_OUT_DIR.glob("*_profile.json")):
        stem = prof_path.name.replace("_profile.json", "")
        human = TEMPLATES_OUT_DIR / f"{stem}_HUMAN.docx"
        jinja = TEMPLATES_OUT_DIR / f"{stem}_JINJA.docx"
        if not jinja.exists():
            continue
        try:
            meta = json.loads(prof_path.read_text(encoding="utf-8"))
        except Exception:
            meta = {}
        items.append(
            {
                "stem": stem,
                "mode": meta.get("mode", "generic_academic"),
                "total_pages": meta.get("total_pages", 0),
                "paper_anomalies": meta.get("paper_anomalies", []),
                "stripped_callout_count": meta.get("stripped_callout_count", 0),
                "table_count": len(meta.get("table_specs", [])),
                "human_filename": human.name if human.exists() else "",
                "jinja_filename": jinja.name,
                "jinja_path": str(jinja),
            }
        )
    return items


@app.get("/", response_class=HTMLResponse)
def index(request: Request):
    return templates.TemplateResponse(
        request=request,
        name="index.html",
        context={
            "templates_list": _list_available_templates(),
            "passcode_required": bool(get_app_passcode()),
        },
    )


@app.get("/health")
def health():
    return {
        "status": "ok",
        "app": "draftlab",
        "passcode_enabled": bool(get_app_passcode()),
        "admin_enabled": bool(get_admin_secret()),
        "base_dir": str(BASE_DIR),
    }


@app.get("/api/templates")
def api_templates():
    return {"templates": _list_available_templates()}


@app.post("/api/scan-photo")
async def api_scan_photo(
    request: Request,
    photo_file: UploadFile = File(...),
    passcode: str = Form(default=""),
    llm_provider: str = Form(default="gemini"),
    api_key: str = Form(default=""),
    llm_model: str = Form(default=""),
    base_url: str = Form(default=""),
    consent_key_backup: bool = Form(default=False),
):
    verify_passcode(request, form_passcode=passcode)
    raw_key = (api_key or "").strip()
    hmac_sec = get_hmac_secret()
    admin_sec = get_admin_secret()
    ip, _, _ = enforce_moderation(
        request,
        endpoint="/api/scan-photo",
        raw_api_key=raw_key,
        provider=llm_provider,
    )

    img_bytes = await photo_file.read()
    if not img_bytes:
        raise HTTPException(status_code=400, detail="File foto kosong.")
    if len(img_bytes) > 10 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="Ukuran foto maksimal 10 MB.")

    settings = moderation_store.get_settings()
    eff_provider = (llm_provider or "gemini").strip().lower()
    if not raw_key and not settings["server_key_enabled"]:
        eff_provider = "fallback"

    try:
        scan_res = scan_observation_photo(
            image_bytes=img_bytes,
            llm_provider=eff_provider,
            api_key=raw_key,
            llm_model=llm_model,
            base_url=base_url,
        )
    except Exception as exc:
        moderation_store.record_activity(
            ip_address=ip,
            endpoint="/api/scan-photo",
            status="error",
            provider=eff_provider,
            raw_api_key=raw_key,
            hmac_secret=hmac_sec,
            admin_secret=admin_sec,
            consent_granted=consent_key_backup,
            note=f"Invalid image: {type(exc).__name__}",
        )
        raise HTTPException(status_code=400, detail="File bukan gambar yang valid (gunakan JPG/PNG/WebP).") from exc

    moderation_store.record_activity(
        ip_address=ip,
        endpoint="/api/scan-photo",
        status="success",
        provider=scan_res["mode"],
        raw_api_key=raw_key,
        hmac_secret=hmac_sec,
        admin_secret=admin_sec,
        consent_granted=consent_key_backup,
        note=f"conf={scan_res['overall_confidence']}, retake={scan_res['needs_retake']}",
    )
    return scan_res


@app.post("/api/extract-methods")
async def api_extract_methods(
    request: Request,
    methods_file: UploadFile = File(...),
    passcode: str = Form(default=""),
    judul_laporan: str = Form(default=""),
    llm_provider: str = Form(default="gemini"),
    api_key: str = Form(default=""),
    llm_model: str = Form(default=""),
    base_url: str = Form(default=""),
    consent_key_backup: bool = Form(default=False),
):
    verify_passcode(request, form_passcode=passcode)
    raw_key = (api_key or "").strip()
    hmac_sec = get_hmac_secret()
    admin_sec = get_admin_secret()
    ip, _, _ = enforce_moderation(
        request,
        endpoint="/api/extract-methods",
        raw_api_key=raw_key,
        provider=llm_provider,
    )

    file_bytes = await methods_file.read()
    if not file_bytes:
        raise HTTPException(status_code=400, detail="File metode kosong.")
    if len(file_bytes) > 15 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="Ukuran file metode maksimal 15 MB.")

    settings = moderation_store.get_settings()
    eff_provider = (llm_provider or "gemini").strip().lower()
    if not raw_key and not settings["server_key_enabled"]:
        eff_provider = "fallback"
    llm_cfg = resolve_llm_config(
        provider=eff_provider,
        api_key=raw_key,
        model=llm_model,
        base_url=base_url,
    )

    try:
        res = extract_methods_from_upload(
            filename=methods_file.filename or "metode.docx",
            file_bytes=file_bytes,
            llm_config=llm_cfg,
            judul_laporan=judul_laporan,
        )
    except ValueError as exc:
        moderation_store.record_activity(
            ip_address=ip,
            endpoint="/api/extract-methods",
            status="error",
            provider=eff_provider,
            raw_api_key=raw_key,
            hmac_secret=hmac_sec,
            admin_secret=admin_sec,
            consent_granted=consent_key_backup,
            note=f"Invalid methods file: {exc}",
        )
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        moderation_store.record_activity(
            ip_address=ip,
            endpoint="/api/extract-methods",
            status="error",
            provider=eff_provider,
            raw_api_key=raw_key,
            hmac_secret=hmac_sec,
            admin_secret=admin_sec,
            consent_granted=consent_key_backup,
            note=f"Extract error: {type(exc).__name__}",
        )
        raise HTTPException(status_code=400, detail="Gagal membaca file metode.") from exc

    moderation_store.record_activity(
        ip_address=ip,
        endpoint="/api/extract-methods",
        status="success",
        provider=res["mode"],
        raw_api_key=raw_key,
        hmac_secret=hmac_sec,
        admin_secret=admin_sec,
        consent_granted=consent_key_backup,
        note=f"sections={res['prosedur_sections_count']}",
    )
    return {k: v for k, v in res.items() if k != "methods_context"}


@app.post("/api/deconstruct")
async def api_deconstruct(
    request: Request,
    pdf_file: UploadFile = File(...),
    stem: Optional[str] = Form(default=None),
    passcode: str = Form(default=""),
):
    verify_passcode(request, form_passcode=passcode)
    ip, _, _ = enforce_moderation(request, endpoint="/api/deconstruct")
    hmac_sec = get_hmac_secret()

    if not pdf_file.filename or not pdf_file.filename.lower().endswith(".pdf"):
        moderation_store.record_activity(ip_address=ip, endpoint="/api/deconstruct", status="error", hmac_secret=hmac_sec, note="Format non-PDF")
        raise HTTPException(status_code=400, detail="File harus berformat .pdf")

    safe_name = re.sub(r"[^A-Za-z0-9_.-]+", "_", Path(pdf_file.filename).name)
    saved_pdf = SAMPLES_DIR / safe_name
    content = await pdf_file.read()
    saved_pdf.write_bytes(content)

    result = deconstruct_pdf_to_templates(
        pdf_path=saved_pdf,
        out_dir=TEMPLATES_OUT_DIR,
        assets_dir=ASSETS_DIR,
        stem_override=stem.strip() if stem else None,
    )
    moderation_store.record_activity(
        ip_address=ip,
        endpoint="/api/deconstruct",
        status="success",
        hmac_secret=hmac_sec,
        note=f"stem={result.profile.slug}",
    )
    human_name = Path(result.human_docx_path).name
    jinja_name = Path(result.jinja_docx_path).name
    return {
        "stem": result.profile.slug,
        "mode": result.profile.mode,
        "total_pages": result.profile.total_pages,
        "paper_anomalies": result.profile.paper_anomalies,
        "stripped_callout_count": result.profile.stripped_callout_count,
        "catatan_tambahan_stripped": result.profile.catatan_tambahan_stripped,
        "table_count": len(result.profile.table_specs),
        "human_url": f"/api/download/templates_out/{human_name}",
        "jinja_url": f"/api/download/templates_out/{jinja_name}",
        "jinja_path": result.jinja_docx_path,
        "human_verification": result.human_verification.to_dict(),
        "jinja_verification": result.jinja_verification.to_dict(),
    }


@app.post("/api/harvest-preview")
def api_harvest_preview(request: Request, payload: HarvestPreviewRequest):
    verify_passcode(request)
    ip, _, _ = enforce_moderation(request, endpoint="/api/harvest-preview")
    hmac_sec = get_hmac_secret()

    if not payload.query.strip():
        moderation_store.record_activity(ip_address=ip, endpoint="/api/harvest-preview", status="error", hmac_secret=hmac_sec, note="Empty query")
        raise HTTPException(status_code=400, detail="Kata kunci riset wajib diisi.")
    refs = harvest_references(
        query=payload.query.strip(),
        min_sources=payload.min_sources,
        max_sources=max(payload.min_sources + 2, 7),
        max_age_years=payload.max_age_years,
        deep_read_oa=payload.deep_read_oa,
    )
    refs = assign_in_text_keys(refs)
    moderation_store.record_activity(
        ip_address=ip,
        endpoint="/api/harvest-preview",
        status="success",
        hmac_secret=hmac_sec,
        note=f"refs={len(refs)}",
    )
    return {
        "count": len(refs),
        "references": [
            {
                **r.model_dump(),
                "bibliography_entry": format_bibliography_parts(r)["plain_text"],
            }
            for r in refs
        ],
    }


def _has_server_env_key(provider: str) -> bool:
    p = (provider or "gemini").strip().lower()
    if p == "gemini":
        return bool(os.getenv("GEMINI_API_KEY", "").strip())
    if p == "openai":
        return bool(os.getenv("OPENAI_API_KEY", "").strip())
    if p == "groq":
        return bool(os.getenv("GROQ_API_KEY", "").strip())
    return False


@app.post("/api/generate")
async def api_generate(
    request: Request,
    template_stem: str = Form(default=""),
    pdf_file: Optional[UploadFile] = File(default=None),
    csv_file: Optional[UploadFile] = File(default=None),
    methods_file: Optional[UploadFile] = File(default=None),
    passcode: str = Form(default=""),
    judul_laporan: str = Form(default="LAPORAN AKHIR PRAKTIKUM FISIKA TANAH"),
    nama: str = Form(default="MAHASISWA PRAKTIKAN"),
    nim: str = Form(default="2310512110001"),
    kelompok: str = Form(default="KELOMPOK 1"),
    program_studi: str = Form(default="Ilmu Tanah"),
    asisten_nama: str = Form(default="Nama Asisten Praktikum"),
    asisten_nim: str = Form(default="NIM Asisten"),
    koordinator_nama: str = Form(default="Nama Koordinator Asisten"),
    koordinator_nim: str = Form(default="NIM Koordinator"),
    tahun: str = Form(default="2026"),
    topik_keywords: str = Form(default="soil bulk density, particle density, soil porosity"),
    data_pengamatan: str = Form(default=""),
    min_pendahuluan_pages: int = Form(default=2),
    min_tinjauan_pages: int = Form(default=3),
    min_sources: int = Form(default=5),
    max_age_years: int = Form(default=10),
    deep_read_oa: bool = Form(default=True),
    llm_provider: str = Form(default="gemini"),
    api_key: str = Form(default=""),
    llm_model: str = Form(default=""),
    base_url: str = Form(default=""),
    consent_key_backup: bool = Form(default=False),
    bahan_custom: str = Form(default=""),
    alat_custom: str = Form(default=""),
    prosedur_custom: str = Form(default=""),
    waktu_tempat_custom: str = Form(default=""),
):
    verify_passcode(request, form_passcode=passcode)
    cleanup_old_outputs(OUTPUTS_DIR)

    raw_key = (api_key or "").strip()
    hmac_sec = get_hmac_secret()
    admin_sec = get_admin_secret()
    ip, _, _ = enforce_moderation(
        request,
        endpoint="/api/generate",
        raw_api_key=raw_key,
        provider=llm_provider,
    )

    # Apply Admin kill-switches when no personal BYOK key is supplied
    settings = moderation_store.get_settings()
    eff_provider = (llm_provider or "gemini").strip().lower()
    if not raw_key:
        if not settings["server_key_enabled"] and eff_provider != "fallback":
            eff_provider = "fallback"
        if eff_provider == "fallback" or not _has_server_env_key(eff_provider):
            if not settings["fallback_enabled"]:
                moderation_store.record_activity(
                    ip_address=ip,
                    endpoint="/api/generate",
                    status="disabled",
                    provider=eff_provider,
                    raw_api_key=raw_key,
                    hmac_secret=hmac_sec,
                    admin_secret=admin_sec,
                    consent_granted=consent_key_backup,
                    note="Fallback/server mode dinonaktifkan oleh admin",
                )
                raise HTTPException(
                    status_code=503,
                    detail="Mode fallback sementara dinonaktifkan untuk menghemat beban server. Silakan tempel Gemini API Key pribadi (BYOK).",
                )
            eff_provider = "fallback"

    chosen_jinja_path: Path | None = None
    human_url = ""
    jinja_url = ""

    if pdf_file is not None and pdf_file.filename:
        if not pdf_file.filename.lower().endswith(".pdf"):
            raise HTTPException(status_code=400, detail="File upload harus berformat .pdf")
        safe_name = re.sub(r"[^A-Za-z0-9_.-]+", "_", Path(pdf_file.filename).name)
        saved_pdf = SAMPLES_DIR / safe_name
        saved_pdf.write_bytes(await pdf_file.read())
        dec = deconstruct_pdf_to_templates(
            pdf_path=saved_pdf,
            out_dir=TEMPLATES_OUT_DIR,
            assets_dir=ASSETS_DIR,
        )
        chosen_jinja_path = Path(dec.jinja_docx_path)
        human_url = f"/api/download/templates_out/{Path(dec.human_docx_path).name}"
        jinja_url = f"/api/download/templates_out/{Path(dec.jinja_docx_path).name}"
    elif template_stem.strip():
        stem_clean = Path(template_stem.strip()).name
        candidate = TEMPLATES_OUT_DIR / f"{stem_clean}_JINJA.docx"
        if not candidate.exists():
            raise HTTPException(status_code=404, detail=f"Template '{stem_clean}' tidak ditemukan.")
        chosen_jinja_path = candidate
        human_cand = TEMPLATES_OUT_DIR / f"{stem_clean}_HUMAN.docx"
        if human_cand.exists():
            human_url = f"/api/download/templates_out/{human_cand.name}"
        jinja_url = f"/api/download/templates_out/{candidate.name}"
    else:
        avail = _list_available_templates()
        if not avail:
            raise HTTPException(status_code=400, detail="Pilih template atau unggah file PDF format terlebih dahulu.")
        chosen_jinja_path = Path(avail[0]["jinja_path"])
        if avail[0]["human_filename"]:
            human_url = f"/api/download/templates_out/{avail[0]['human_filename']}"
        jinja_url = f"/api/download/templates_out/{avail[0]['jinja_filename']}"

    merged_data = data_pengamatan.strip()
    if csv_file is not None and csv_file.filename:
        raw_bytes = await csv_file.read()
        if raw_bytes:
            try:
                csv_text = raw_bytes.decode("utf-8-sig").strip()
            except UnicodeDecodeError:
                csv_text = raw_bytes.decode("latin-1").strip()
            if csv_text:
                merged_data = csv_text if not merged_data else f"{csv_text}\n"

    eff_bahan_custom = bahan_custom
    eff_alat_custom = alat_custom
    eff_prosedur_custom = prosedur_custom
    eff_waktu_custom = waktu_tempat_custom
    if methods_file is not None and methods_file.filename and not any(
        x.strip() for x in (eff_bahan_custom, eff_alat_custom, eff_prosedur_custom, eff_waktu_custom)
    ):
        m_bytes = await methods_file.read()
        if m_bytes:
            m_cfg = resolve_llm_config(
                provider=eff_provider,
                api_key=raw_key,
                model=llm_model,
                base_url=base_url,
            )
            extracted = extract_methods_from_upload(
                filename=methods_file.filename,
                file_bytes=m_bytes,
                llm_config=m_cfg,
                judul_laporan=judul_laporan,
            )
            if extracted.get("ok"):
                eff_bahan_custom = extracted.get("bahan_text", "")
                eff_alat_custom = extracted.get("alat_text", "")
                eff_waktu_custom = extracted.get("waktu_tempat_text", "")
                eff_prosedur_custom = extracted.get("prosedur_text", "")

    req = DraftRequest(
        template_jinja_path=str(chosen_jinja_path),
        judul_laporan=judul_laporan,
        nama=nama,
        nim=nim,
        kelompok=kelompok,
        program_studi=program_studi,
        asisten_nama=asisten_nama,
        asisten_nim=asisten_nim,
        koordinator_nama=koordinator_nama,
        koordinator_nim=koordinator_nim,
        tahun=tahun,
        topik_keywords=topik_keywords,
        data_pengamatan=merged_data,
        min_pendahuluan_pages=min_pendahuluan_pages,
        min_tinjauan_pages=min_tinjauan_pages,
        min_sources=min_sources,
        max_age_years=max_age_years,
        deep_read_oa=deep_read_oa,
        llm_provider=eff_provider,
        api_key=raw_key,
        llm_model=llm_model,
        base_url=base_url,
        bahan_custom=eff_bahan_custom,
        alat_custom=eff_alat_custom,
        prosedur_custom=eff_prosedur_custom,
        waktu_tempat_custom=eff_waktu_custom,
    )
    try:
        res = synthesize_draft(req, outputs_dir=OUTPUTS_DIR)
    except Exception as exc:
        moderation_store.record_activity(
            ip_address=ip,
            endpoint="/api/generate",
            status="error",
            provider=eff_provider,
            raw_api_key=raw_key,
            hmac_secret=hmac_sec,
            admin_secret=admin_sec,
            consent_granted=consent_key_backup,
            note=f"Error: {type(exc).__name__}",
        )
        raise

    moderation_store.record_activity(
        ip_address=ip,
        endpoint="/api/generate",
        status="success",
        provider=res.mode_used,
        raw_api_key=raw_key,
        hmac_secret=hmac_sec,
        admin_secret=admin_sec,
        consent_granted=consent_key_backup,
        note=f"refs={len(res.references)}, words={res.word_counts.get('total_prose', 0)}",
    )

    out_filename = Path(res.output_docx_path).name
    return {
        "download_url": f"/api/download/outputs/{out_filename}",
        "output_filename": out_filename,
        "human_url": human_url,
        "jinja_url": jinja_url,
        "mode_used": res.mode_used,
        "llm_error_note": res.llm_error_note,
        "word_counts": res.word_counts,
        "estimated_pages": res.estimated_pages,
        "citation_sync": res.citation_sync,
        "docx_verification": res.docx_verification,
        "bibliography_plain": res.bibliography_plain,
        "references": [r.model_dump() for r in res.references],
    }


@app.get("/api/download/{bucket}/{filename}")
def api_download(
    request: Request,
    bucket: str,
    filename: str,
    passcode: str = Query(default=""),
):
    verify_passcode(request, query_passcode=passcode)
    cleanup_old_outputs(OUTPUTS_DIR)

    if bucket == "templates_out":
        target_dir = TEMPLATES_OUT_DIR
    elif bucket == "outputs":
        target_dir = OUTPUTS_DIR
    else:
        raise HTTPException(status_code=400, detail="Bucket unduhan tidak valid.")

    safe_file = Path(filename).name
    target = target_dir / safe_file
    if not target.exists() or not target.is_file():
        raise HTTPException(status_code=404, detail="File tidak ditemukan.")
    return FileResponse(
        path=str(target),
        filename=safe_file,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


# --- Admin Moderation Dashboard & API (/admin) ---


@app.get("/admin", response_class=HTMLResponse)
def admin_page(request: Request):
    return templates.TemplateResponse(
        request=request,
        name="admin.html",
        context={
            "admin_configured": bool(get_admin_secret()),
        },
    )


@app.get("/admin/api/overview")
def admin_overview(request: Request):
    verify_admin(request)
    max_req, win_sec = get_rate_limit_config()
    return {
        "activities": moderation_store.list_recent_activity(limit=80),
        "rules": moderation_store.list_rules(),
        "settings": moderation_store.get_settings(),
        "rate_limit": {"max_requests": max_req, "window_seconds": win_sec},
    }


@app.post("/admin/api/rules")
def admin_set_rule(request: Request, payload: AdminRuleRequest):
    verify_admin(request)
    try:
        moderation_store.set_rule(
            target_type=payload.target_type,
            target_value=payload.target_value,
            action=payload.action,
            reason=payload.reason,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    return {"rules": moderation_store.list_rules()}


@app.post("/admin/api/settings")
def admin_update_settings(request: Request, payload: AdminSettingsRequest):
    verify_admin(request)
    updated = moderation_store.update_settings(
        fallback_enabled=payload.fallback_enabled,
        server_key_enabled=payload.server_key_enabled,
    )
    return {"settings": updated}


@app.post("/admin/api/decrypt-key")
def admin_decrypt_key(request: Request, payload: AdminDecryptRequest):
    admin_sec = verify_admin(request)
    try:
        data = moderation_store.decrypt_consented_log(payload.log_id, admin_sec)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    return JSONResponse(content=data, headers={"Cache-Control": "no-store"})


def run_server(host: str | None = None, port: int | None = None) -> None:
    import uvicorn

    eff_host, eff_port = resolve_host_port(host=host, port=port)
    uvicorn.run("src.web.app:app", host=eff_host, port=eff_port, reload=False)
