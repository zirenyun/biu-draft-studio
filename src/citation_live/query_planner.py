"""Bilingual (ID + EN) query planner & parameter-driven query decomposition."""

from __future__ import annotations

import json
import re
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    from src.drafter.llm_client import LLMConfig

BILINGUAL_GLOSSARY: dict[str, str] = {
    "bulk density": "kerapatan isi tanah bobot isi",
    "kerapatan isi": "soil bulk density",
    "bobot isi": "soil bulk density",
    "particle density": "kerapatan partikel tanah berat jenis",
    "kerapatan partikel": "soil particle density",
    "soil porosity": "porositas tanah ruang pori",
    "porosity": "porositas tanah",
    "porositas": "soil porosity",
    "kadar air": "soil water content field capacity",
    "kapasitas lapang": "soil field capacity water retention",
    "tekstur tanah": "soil texture pipette method",
    "pasir": "soil sand silt clay texture",
    "hantaran hidrolik": "saturated hydraulic conductivity soil",
    "permeabilitas": "soil hydraulic conductivity permeability",
    "kemantapan agregat": "soil aggregate stability",
    "gambut": "tropical peat soil decomposition fiber",
    "von post": "peat humification von post degree decomposition",
    "kadar serat": "peat fiber content organic soil",
    "tanah": "soil",
    "fisika tanah": "soil physical properties",
    "sifat fisik tanah": "soil physical properties",
    "dekomposisi": "decomposition",
    "bahan organik": "soil organic matter",
}


def _dedupe(items: list[str], limit: int = 4) -> list[str]:
    seen: set[str] = set()
    out: list[str] = []
    for item in items:
        clean = " ".join(item.split()).strip()
        low = clean.lower()
        if clean and low not in seen:
            seen.add(low)
            out.append(clean)
        if len(out) >= limit:
            break
    return out


def _deterministic_bilingual_plan(topic_keywords: str, observation_data: str = "") -> dict[str, list[str]]:
    raw = (topic_keywords or "").strip()
    low_all = f"{raw} {observation_data}".lower()
    parts = [p.strip() for p in re.split(r"[,;\n]+", raw) if p.strip()]

    en_queries: list[str] = []
    id_queries: list[str] = []

    if raw:
        en_queries.append(raw)

    # Translate or expand topic tokens
    translated_id_terms: list[str] = []
    translated_en_terms: list[str] = []
    for src_term, tgt_term in BILINGUAL_GLOSSARY.items():
        if src_term in low_all:
            if any(w in src_term for w in ("tanah", "kerapatan", "bobot", "porositas", "kadar", "kapasitas", "tekstur", "pasir", "hantaran", "permeabilitas", "kemantapan", "gambut", "dekomposisi", "bahan organik")):
                translated_en_terms.append(tgt_term)
            else:
                translated_id_terms.append(tgt_term)

    if translated_en_terms:
        en_queries.append(" ".join(translated_en_terms[:3]))
    if len(parts) >= 2:
        en_queries.append(" ".join(parts[:2]))
        if len(parts) >= 3:
            en_queries.append(f"{parts[0]} {parts[-1]}")

    if translated_id_terms:
        id_queries.append(" ".join(translated_id_terms[:3]))

    # Add targeted sub-queries derived from observed lab/field parameters
    if any(k in low_all for k in ("gambut", "von post", "serat", "peat")):
        id_queries.append("sifat fisik tanah gambut kerapatan isi porositas kadar serat")
        en_queries.append("tropical peat soil bulk density porosity decomposition")
    if any(k in low_all for k in ("ka lapang", "kapasitas lapang", "water retention")):
        id_queries.append("kadar air kapasitas lapang porositas tanah")
        en_queries.append("soil field capacity water retention bulk density")
    if any(k in low_all for k in ("ks", "hantaran hidrolik", "hydraulic")):
        id_queries.append("hantaran hidrolik jenuh permeabilitas tanah")
        en_queries.append("soil saturated hydraulic conductivity porosity")
    if any(k in low_all for k in ("pasir", "debu", "liat", "tekstur")):
        id_queries.append("tekstur tanah kerapatan isi porositas tanah pertanian")

    if not id_queries:
        id_queries.append(f"sifat fisik tanah {raw}".strip() if "tanah" not in raw.lower() else raw)
    if not en_queries:
        en_queries.append(raw or "soil physical properties")

    return {
        "en": _dedupe(en_queries, limit=3),
        "id": _dedupe(id_queries, limit=3),
    }


def plan_bilingual_queries(
    topic_keywords: str,
    observation_data: str = "",
    llm_config: LLMConfig | None = None,
) -> dict[str, list[str]]:
    """Produce targeted English & Indonesian search queries, optionally boosted by BYOK LLM."""
    base = _deterministic_bilingual_plan(topic_keywords, observation_data)
    if llm_config is None or llm_config.provider == "fallback" or not llm_config.api_key:
        return base

    from src.drafter.llm_client import generate_text

    system_prompt = (
        "You are an academic research librarian. Return ONLY valid JSON with keys "
        "'en' (list of 2-3 concise English academic search queries) and "
        "'id' (list of 2-3 concise Indonesian academic search queries). No markdown."
    )
    user_prompt = json.dumps(
        {
            "topic_keywords": topic_keywords,
            "observation_notes": observation_data[:400],
        },
        ensure_ascii=False,
    )
    try:
        raw = generate_text(user_prompt, system_prompt=system_prompt, config=llm_config, max_tokens=512, temperature=0.2)
        cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw.strip(), flags=re.IGNORECASE)
        parsed: dict[str, Any] = json.loads(cleaned)
        en_list = [str(x).strip() for x in parsed.get("en", []) if str(x).strip()]
        id_list = [str(x).strip() for x in parsed.get("id", []) if str(x).strip()]
        return {
            "en": _dedupe(en_list + base["en"], limit=3),
            "id": _dedupe(id_list + base["id"], limit=3),
        }
    except Exception:
        return base
