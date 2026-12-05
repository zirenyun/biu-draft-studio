"""Photo-to-table observation scanner with image clarity scoring, BYOK Vision OCR, and editable fallback."""

from __future__ import annotations

import base64
import csv
import io
import json
import re
from typing import Any

import httpx
from PIL import Image, ImageFilter, ImageOps, ImageStat

from .llm_client import LLMConfig, resolve_llm_config

TABLE_COLUMNS: list[dict[str, str]] = [
    {"key": "jenis_tanah", "label": "Jenis Tanah"},
    {"key": "bd", "label": "BD (g/cm3)"},
    {"key": "pd", "label": "PD (g/cm3)"},
    {"key": "porositas", "label": "Porositas (%)"},
    {"key": "ka_lapang", "label": "KA Lapang (%)"},
    {"key": "ka_kapasitas_lapang", "label": "Kap. Lapang (%)"},
    {"key": "pasir", "label": "Pasir (%)"},
    {"key": "debu", "label": "Debu (%)"},
    {"key": "liat", "label": "Liat (%)"},
    {"key": "ks", "label": "Ks (cm/jam)"},
    {"key": "von_post", "label": "Von Post"},
    {"key": "kadar_serat", "label": "Serat (%)"},
    {"key": "kadar_abu", "label": "Abu (%)"},
]

STARTER_ROWS: list[dict[str, dict[str, Any]]] = [
    {
        "jenis_tanah": {"value": "Tanah mineral kasar", "confidence": 0.9},
        "bd": {"value": "", "confidence": 0.5},
        "pd": {"value": "", "confidence": 0.5},
        "porositas": {"value": "", "confidence": 0.5},
    },
    {
        "jenis_tanah": {"value": "Tanah mineral sedang", "confidence": 0.9},
        "bd": {"value": "", "confidence": 0.5},
        "pd": {"value": "", "confidence": 0.5},
        "porositas": {"value": "", "confidence": 0.5},
    },
    {
        "jenis_tanah": {"value": "Tanah gambut", "confidence": 0.9},
        "bd": {"value": "", "confidence": 0.5},
        "pd": {"value": "", "confidence": 0.5},
        "porositas": {"value": "", "confidence": 0.5},
    },
]


def analyze_image_quality(image_bytes: bytes) -> dict[str, Any]:
    """Assess photo resolution, brightness, and edge sharpness using Pillow."""
    with Image.open(io.BytesIO(image_bytes)) as raw_img:
        img = ImageOps.exif_transpose(raw_img)
        w, h = img.size
        gray = img.convert("L")
        stat = ImageStat.Stat(gray)
        brightness = float(stat.mean[0])

        # Resize to consistent analysis canvas for scale-invariant edge sharpness
        scale_img = gray.copy()
        scale_img.thumbnail((800, 800))
        edges = scale_img.filter(ImageFilter.FIND_EDGES)
        edge_stat = ImageStat.Stat(edges)
        edge_std = float(edge_stat.stddev[0])
        edge_mean = float(edge_stat.mean[0])

    # Typical sharp text/table photo has edge_std >= 18-35; blank/blurry < 10
    sharpness_score = min(100.0, round((edge_std / 24.0) * 75.0 + (edge_mean / 12.0) * 25.0, 1))
    issues: list[str] = []

    if min(w, h) < 300:
        issues.append("Resolusi foto terlalu kecil; foto ulang dari jarak lebih dekat.")
    if brightness < 40:
        issues.append("Foto terlalu gelap; nyalakan lampu atau flash saat memotret.")
    elif brightness > 242:
        issues.append("Foto terlalu terang / silau; hindari pantulan cahaya langsung.")
    if sharpness_score < 42:
        issues.append("Foto terlihat buram atau kurang fokus; stabilkan kamera sebelum memotret.")

    res_penalty = 20.0 if min(w, h) < 300 else 0.0
    bright_penalty = 20.0 if (brightness < 40 or brightness > 242) else 0.0
    clarity_score = round(max(5.0, min(99.0, sharpness_score - res_penalty - bright_penalty)), 1)
    blur_warning = bool(issues) or clarity_score < 45.0

    return {
        "width": w,
        "height": h,
        "brightness": round(brightness, 1),
        "sharpness_score": sharpness_score,
        "clarity_score": clarity_score,
        "blur_warning": blur_warning,
        "issues": issues,
    }


def _prepare_jpeg_base64(image_bytes: bytes, max_dim: int = 1600) -> str:
    with Image.open(io.BytesIO(image_bytes)) as raw_img:
        img = ImageOps.exif_transpose(raw_img).convert("RGB")
        img.thumbnail((max_dim, max_dim))
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=85, optimize=True)
        return base64.b64encode(buf.getvalue()).decode("ascii")


def _call_vision_llm(image_b64: str, config: LLMConfig, prompt: str | None = None) -> str:
    col_keys = [c["key"] for c in TABLE_COLUMNS]
    if prompt is None:
        prompt = (
            "Baca seluruh angka dan nama sampel tanah pada foto tabel/catatan praktikum Fisika Tanah ini. "
            "Kembalikan HANYA JSON valid tanpa markdown fence dengan struktur:\n"
            '{"rows": [{"jenis_tanah": {"value": "...", "confidence": 0.95}, '
            '"bd": {"value": "1.48", "confidence": 0.90}, ...}], "notes": "..."}\n'
            f"Gunakan key kolom berikut bila terbaca: {', '.join(col_keys)}. "
            "Beri skor confidence 0.0-1.0 secara jujur per sel: "
            "< 0.65 jika tulisan tangan/angka buram, terpotong, atau meragukan; >= 0.85 jika sangat jelas. "
            "Jangan mengarang angka; kosongkan string value jika sel kosong."
        )

    with httpx.Client(timeout=60.0) as client:
        if config.provider == "gemini":
            url = (
                f"https://generativelanguage.googleapis.com/v1beta/models/"
                f"{config.model}:generateContent?key={config.api_key}"
            )
            payload = {
                "contents": [
                    {
                        "role": "user",
                        "parts": [
                            {"text": prompt},
                            {"inline_data": {"mime_type": "image/jpeg", "data": image_b64}},
                        ],
                    }
                ],
                "generationConfig": {"temperature": 0.1, "maxOutputTokens": 4096},
            }
            resp = client.post(url, json=payload)
            resp.raise_for_status()
            parts = resp.json().get("candidates", [{}])[0].get("content", {}).get("parts", [])
            return "\n".join(p.get("text", "") for p in parts).strip()

        base = config.base_url.rstrip("/")
        url = f"{base}/chat/completions"
        headers = {"Authorization": f"Bearer {config.api_key}", "Content-Type": "application/json"}
        model_name = config.model
        if config.provider == "groq" and "vision" not in model_name and "llama-4" not in model_name:
            model_name = "meta-llama/llama-4-scout-17b-16e-instruct"
        payload = {
            "model": model_name,
            "messages": [
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": prompt},
                        {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{image_b64}"}},
                    ],
                }
            ],
            "temperature": 0.1,
            "max_tokens": 4096,
        }
        resp = client.post(url, headers=headers, json=payload)
        resp.raise_for_status()
        return (resp.json()["choices"][0]["message"]["content"] or "").strip()


def _normalize_rows(raw_rows: list[dict[str, Any]]) -> list[dict[str, dict[str, Any]]]:
    normalized: list[dict[str, dict[str, Any]]] = []
    for r in raw_rows:
        row_out: dict[str, dict[str, Any]] = {}
        has_any = False
        for col in TABLE_COLUMNS:
            k = col["key"]
            cell = r.get(k)
            if isinstance(cell, dict):
                val = str(cell.get("value") or "").strip()
                try:
                    conf = float(cell.get("confidence", 0.5))
                except (TypeError, ValueError):
                    conf = 0.5
            elif cell is not None:
                val = str(cell).strip()
                conf = 0.8 if val else 0.5
            else:
                val = ""
                conf = 1.0
            conf = round(max(0.0, min(1.0, conf)), 2)
            if val:
                has_any = True
            row_out[k] = {"value": val, "confidence": conf}
        if has_any:
            normalized.append(row_out)
    return normalized


def rows_to_csv(rows: list[dict[str, dict[str, Any]]]) -> str:
    """Serialize editable table rows to clean CSV containing only active columns."""
    active_keys = ["jenis_tanah"]
    for col in TABLE_COLUMNS[1:]:
        k = col["key"]
        if any((r.get(k, {}).get("value") or "").strip() for r in rows):
            active_keys.append(k)
    if len(active_keys) == 1:
        active_keys.extend(["bd", "pd", "porositas"])

    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\n")
    writer.writerow(active_keys)
    for r in rows:
        writer.writerow([(r.get(k, {}).get("value") or "").strip() for k in active_keys])
    return buf.getvalue().strip()


def scan_observation_photo(
    image_bytes: bytes,
    llm_provider: str = "gemini",
    api_key: str = "",
    llm_model: str = "",
    base_url: str = "",
) -> dict[str, Any]:
    """Analyze photo clarity and extract editable soil-physics table with per-cell confidence scores."""
    quality = analyze_image_quality(image_bytes)
    cfg = resolve_llm_config(provider=llm_provider, api_key=api_key, model=llm_model, base_url=base_url)

    if cfg.provider == "fallback":
        starter = _normalize_rows(STARTER_ROWS)
        retake_reason = (
            " ".join(quality["issues"])
            if quality["issues"]
            else "Mode gratis aktif (tanpa Gemini API Key): isi atau koreksi angka pada tabel ilustrasi di bawah sambil melihat foto, atau aktifkan AI Gemini untuk scan otomatis."
        )
        return {
            "mode": "manual_assist",
            "overall_confidence": quality["clarity_score"],
            "needs_retake": quality["blur_warning"],
            "retake_reason": retake_reason,
            "image_quality": quality,
            "low_confidence_cells": 0,
            "columns": TABLE_COLUMNS,
            "rows": starter,
            "formatted_csv": rows_to_csv(starter),
            "notes": "Tabel ilustrasi siap diedit manual.",
        }

    try:
        b64 = _prepare_jpeg_base64(image_bytes)
        raw_text = _call_vision_llm(b64, cfg)
        cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_text.strip(), flags=re.IGNORECASE)
        parsed = json.loads(cleaned)
        norm_rows = _normalize_rows(parsed.get("rows") or [])
        if not norm_rows:
            raise ValueError("Tidak ada baris data terbaca dari foto.")

        non_empty_confs = [
            cell["confidence"]
            for row in norm_rows
            for cell in row.values()
            if cell["value"]
        ]
        mean_cell_conf = (sum(non_empty_confs) / len(non_empty_confs)) if non_empty_confs else 0.5
        low_cells = sum(1 for c in non_empty_confs if c < 0.75)

        overall_conf = round(
            min(99.0, max(5.0, (mean_cell_conf * 100.0) * 0.75 + quality["clarity_score"] * 0.25)),
            1,
        )
        needs_retake = bool(quality["blur_warning"] or overall_conf < 70.0 or low_cells >= 3)

        reasons = list(quality["issues"])
        if low_cells > 0:
            reasons.append(f"{low_cells} sel angka memiliki keyakinan rendah (<75%); periksa sorotan warna atau foto ulang.")
        if overall_conf < 70.0 and not reasons:
            reasons.append("Skor keterbacaan di bawah 70%; disarankan foto ulang lebih jelas atau koreksi langsung di tabel.")

        return {
            "mode": f"vision_{cfg.provider}",
            "overall_confidence": overall_conf,
            "needs_retake": needs_retake,
            "retake_reason": " ".join(reasons),
            "image_quality": quality,
            "low_confidence_cells": low_cells,
            "columns": TABLE_COLUMNS,
            "rows": norm_rows,
            "formatted_csv": rows_to_csv(norm_rows),
            "notes": str(parsed.get("notes") or "Scan foto selesai.").strip(),
        }
    except Exception as exc:
        starter = _normalize_rows(STARTER_ROWS)
        return {
            "mode": "manual_assist",
            "overall_confidence": round(min(65.0, quality["clarity_score"]), 1),
            "needs_retake": True,
            "retake_reason": f"OCR otomatis gagal membaca tabel ({type(exc).__name__}). Silakan foto ulang lebih jelas atau isi tabel ilustrasi di bawah.",
            "image_quality": quality,
            "low_confidence_cells": 0,
            "columns": TABLE_COLUMNS,
            "rows": starter,
            "formatted_csv": rows_to_csv(starter),
            "notes": "Fallback ke tabel koreksi manual.",
        }
