"""Safe in-memory Open-Access PDF full-text extractor for evidence-grounded drafting."""

from __future__ import annotations

import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import TYPE_CHECKING

import httpx
import pymupdf

if TYPE_CHECKING:
    from .harvester import AcademicReference

MAX_PDF_BYTES = 8 * 1024 * 1024  # 8 MB cap per PDF
MAX_PDF_PAGES = 15

SECTION_HINTS = (
    "results",
    "discussion",
    "conclusion",
    "methods",
    "methodology",
    "hasil",
    "pembahasan",
    "kesimpulan",
    "metode",
)

QUANT_PATTERN = re.compile(
    r"(\d+(?:[.,]\d+)?\s*(?:%|g/cm|g\s*cm|mg/cm|cm/h|cm/jam|mm/h|kpa|mpa|p\s*[<≤=]|r2|r²))",
    re.IGNORECASE,
)


def extract_abstract_key_finding(abstract: str) -> str:
    """Select 1-2 high-signal quantitative or conclusive sentences from an abstract."""
    if not abstract:
        return ""
    sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+", abstract.strip()) if len(s.strip()) > 25]
    if not sents:
        return abstract.strip()[:300]

    scored: list[tuple[float, int, str]] = []
    for idx, sent in enumerate(sents):
        low = sent.lower()
        score = 0.0
        if QUANT_PATTERN.search(sent):
            score += 3.0
        if any(w in low for w in ("showed", "found", "indicated", "increased", "decreased", "correlation", "significant", "menunjukkan", "berpengaruh", "signifikan", "berkorelasi")):
            score += 2.0
        if idx >= len(sents) - 2:
            score += 0.5
        scored.append((score, idx, sent))

    scored.sort(key=lambda x: (-x[0], x[1]))
    top = sorted(scored[:2], key=lambda x: x[1])
    return " ".join(item[2] for item in top)[:360]


def _extract_relevant_text_from_pdf_bytes(raw_bytes: bytes, keywords: list[str]) -> tuple[str, str]:
    if not raw_bytes or not raw_bytes.lstrip()[:8].startswith(b"%PDF-"):
        return "", ""

    kw_tokens = {
        tok.lower()
        for kw in keywords
        for tok in re.findall(r"[A-Za-z0-9]{3,}", kw)
    }

    doc = pymupdf.open(stream=raw_bytes, filetype="pdf")
    try:
        pages_text: list[str] = []
        for idx in range(min(len(doc), MAX_PDF_PAGES)):
            txt = doc[idx].get_text("text") or ""
            if txt.strip():
                pages_text.append(txt)
    finally:
        doc.close()

    if not pages_text:
        return "", ""

    full_text = "\n".join(pages_text)
    paragraphs = [
        " ".join(p.split()).strip()
        for p in re.split(r"\n\s*\n+", full_text)
        if len(" ".join(p.split()).strip()) >= 80
    ]
    if not paragraphs:
        paragraphs = [
            " ".join(full_text.split())[i : i + 500]
            for i in range(0, min(len(full_text), 4000), 500)
        ]

    scored_paras: list[tuple[float, int, str]] = []
    in_target_section = False
    for idx, para in enumerate(paragraphs):
        low = para.lower()
        if any(h in low[:80] for h in SECTION_HINTS):
            in_target_section = True
        if "references" in low[:30] or "daftar pustaka" in low[:35]:
            break

        p_tokens = set(re.findall(r"[a-z0-9]{3,}", low))
        overlap = len(kw_tokens & p_tokens) if kw_tokens else 0
        quant_hits = len(QUANT_PATTERN.findall(para))
        sec_bonus = 2.5 if in_target_section else 0.0
        score = overlap * 1.5 + min(quant_hits, 4) * 1.2 + sec_bonus
        if score > 0:
            scored_paras.append((score, idx, para))

    if not scored_paras:
        excerpt = " ".join(paragraphs[:4])[:2400]
        return excerpt, extract_abstract_key_finding(excerpt)

    scored_paras.sort(key=lambda x: (-x[0], x[1]))
    chosen = sorted(scored_paras[:6], key=lambda x: x[1])
    excerpt = "\n\n".join(c[2] for c in chosen)[:2400]
    key_finding = extract_abstract_key_finding(chosen[0][2])
    return excerpt, key_finding


def extract_oa_pdf_evidence(
    pdf_url: str,
    keywords: list[str],
    timeout_sec: float = 8.0,
    max_bytes: int = MAX_PDF_BYTES,
    client: httpx.Client | None = None,
) -> tuple[str, str]:
    """Download an Open-Access PDF safely (stream + size cap) and extract evidence excerpts."""
    url = (pdf_url or "").strip()
    if not url or not url.lower().startswith(("http://", "https://")):
        return "", ""

    owns_client = client is None
    http = client or httpx.Client(follow_redirects=True, timeout=timeout_sec)
    headers = {"User-Agent": "draftlab/1.2 (mailto:research@draftlab.local)"}

    try:
        with http.stream("GET", url, headers=headers, timeout=timeout_sec) as resp:
            if resp.status_code != 200:
                return "", ""
            ctype = (resp.headers.get("content-type") or "").lower()
            if ctype and "html" in ctype and "pdf" not in ctype:
                return "", ""
            chunks: list[bytes] = []
            total = 0
            for chunk in resp.iter_bytes(chunk_size=65536):
                total += len(chunk)
                if total > max_bytes:
                    return "", ""
                chunks.append(chunk)
            raw_bytes = b"".join(chunks)
        return _extract_relevant_text_from_pdf_bytes(raw_bytes, keywords)
    except Exception:
        return "", ""
    finally:
        if owns_client:
            http.close()


def enrich_references_with_full_text(
    refs: list[AcademicReference],
    keywords: list[str],
    max_pdfs: int = 4,
    timeout_sec: float = 8.0,
) -> list[AcademicReference]:
    """Concurrently extract full-text excerpts from OA PDF references until up to max_pdfs succeed."""
    for r in refs:
        if not r.key_findings:
            r.key_findings = extract_abstract_key_finding(r.abstract)

    oa_candidates = [
        r for r in refs
        if r.oa_pdf_url and "doi.org/" not in r.oa_pdf_url.lower()
    ]
    # Prefer direct HTTPS .pdf URLs first
    oa_candidates.sort(
        key=lambda r: (
            0 if r.oa_pdf_url.lower().startswith("https://") else 1,
            0 if ".pdf" in r.oa_pdf_url.lower() else 1,
        )
    )
    if not oa_candidates:
        return refs

    def _worker(ref: AcademicReference) -> tuple[str, str]:
        return extract_oa_pdf_evidence(ref.oa_pdf_url, keywords=keywords, timeout_sec=timeout_sec)

    extracted = 0
    with ThreadPoolExecutor(max_workers=min(6, len(oa_candidates))) as pool:
        future_map = {pool.submit(_worker, ref): ref for ref in oa_candidates}
        for fut in as_completed(future_map):
            ref = future_map[fut]
            try:
                excerpt, finding = fut.result()
            except Exception:
                excerpt, finding = "", ""
            if excerpt and extracted < max_pdfs:
                ref.full_text_excerpt = excerpt
                ref.evidence_level = "full_text_oa"
                if finding:
                    ref.key_findings = finding
                extracted += 1
    return refs
