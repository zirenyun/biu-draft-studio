"""FastAPI web application for PDF deconstruction, live citation preview, and .docx drafting."""

from __future__ import annotations

import hmac
import json
import os
import re
import time
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, File, Form, HTTPException, Query, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel

from src.citation_live.formatter import assign_in_text_keys, format_bibliography_parts
from src.citation_live.harvester import harvest_references
from src.deconstructor.slot_synthesizer import deconstruct_pdf_to_templates
from src.drafter.synthesizer import DraftRequest, synthesize_draft

BASE_DIR = Path(__file__).resolve().parents[2]
SAMPLES_DIR = BASE_DIR / "samples"
ASSETS_DIR = BASE_DIR / "assets"
TEMPLATES_OUT_DIR = BASE_DIR / "templates_out"
OUTPUTS_DIR = BASE_DIR / "outputs"

for _d in (SAMPLES_DIR, ASSETS_DIR, TEMPLATES_OUT_DIR, OUTPUTS_DIR):
    _d.mkdir(parents=True, exist_ok=True)

WEB_DIR = Path(__file__).resolve().parent
templates = Jinja2Templates(directory=str(WEB_DIR / "templates"))

app = FastAPI(title="BIU Draft Studio", version="1.1.0")
app.mount("/static", StaticFiles(directory=str(WEB_DIR / "static")), name="static")

DEFAULT_OUTPUT_MAX_AGE_SECONDS = 7200  # 2 hours


class HarvestPreviewRequest(BaseModel):
    query: str
    min_sources: int = 5
    max_age_years: int = 10


def get_app_passcode() -> str:
    return os.getenv("APP_PASSCODE", "").strip()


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


def resolve_host_port(host: str | None = None, port: int | None = None) -> tuple[str, int]:
    """Resolve bind host and port for local dev, Hugging Face Spaces (7860), and Railway ($PORT)."""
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
        "app": "biu-draft-studio",
        "passcode_enabled": bool(get_app_passcode()),
        "base_dir": str(BASE_DIR),
    }


@app.get("/api/templates")
def api_templates():
    return {"templates": _list_available_templates()}


@app.post("/api/deconstruct")
async def api_deconstruct(
    request: Request,
    pdf_file: UploadFile = File(...),
    stem: Optional[str] = Form(default=None),
    passcode: str = Form(default=""),
):
    verify_passcode(request, form_passcode=passcode)
    if not pdf_file.filename or not pdf_file.filename.lower().endswith(".pdf"):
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
    if not payload.query.strip():
        raise HTTPException(status_code=400, detail="Kata kunci riset wajib diisi.")
    refs = harvest_references(
        query=payload.query.strip(),
        min_sources=payload.min_sources,
        max_sources=max(payload.min_sources + 2, 7),
        max_age_years=payload.max_age_years,
    )
    refs = assign_in_text_keys(refs)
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


@app.post("/api/generate")
async def api_generate(
    request: Request,
    template_stem: str = Form(default=""),
    pdf_file: Optional[UploadFile] = File(default=None),
    csv_file: Optional[UploadFile] = File(default=None),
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
    llm_provider: str = Form(default="gemini"),
    api_key: str = Form(default=""),
    llm_model: str = Form(default=""),
    base_url: str = Form(default=""),
):
    verify_passcode(request, form_passcode=passcode)
    cleanup_old_outputs(OUTPUTS_DIR)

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
        llm_provider=llm_provider,
        api_key=api_key,
        llm_model=llm_model,
        base_url=base_url,
    )
    res = synthesize_draft(req, outputs_dir=OUTPUTS_DIR)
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


def run_server(host: str | None = None, port: int | None = None) -> None:
    import uvicorn

    eff_host, eff_port = resolve_host_port(host=host, port=port)
    uvicorn.run("src.web.app:app", host=eff_host, port=eff_port, reload=False)
