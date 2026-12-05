"""Live literature harvester using OpenAlex API + Crossref DOI verification (no API key required)."""

from __future__ import annotations

import html
import os
import re
from datetime import datetime
from urllib.parse import quote

import httpx
from pydantic import BaseModel, Field

OPENALEX_WORKS_URL = "https://api.openalex.org/works"
CROSSREF_WORKS_URL = "https://api.crossref.org/works"


class Author(BaseModel):
    family: str
    given: str = ""


class AcademicReference(BaseModel):
    title: str
    authors: list[Author] = Field(default_factory=list)
    year: int
    journal: str = ""
    volume: str = ""
    issue: str = ""
    pages: str = ""
    doi: str = ""
    url: str = ""
    abstract: str = ""
    cited_by_count: int = 0
    verified_doi: bool = False
    source_api: str = "OpenAlex+Crossref"
    in_text_key: str = ""


def _clean_jats_text(text: str) -> str:
    if not text:
        return ""
    text = html.unescape(text)
    text = re.sub(r"<[^>]+>", " ", text)
    text = html.unescape(text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def reconstruct_openalex_abstract(inverted_index: dict[str, list[int]] | None) -> str:
    """Reconstruct readable abstract text from OpenAlex abstract_inverted_index."""
    if not inverted_index:
        return ""
    tokens: list[tuple[int, str]] = []
    for word, positions in inverted_index.items():
        for pos in positions:
            tokens.append((pos, word))
    tokens.sort(key=lambda x: x[0])
    raw = " ".join(word for _, word in tokens)
    return _clean_jats_text(raw)


def _normalize_doi(raw_doi: str | None) -> str:
    if not raw_doi:
        return ""
    d = raw_doi.strip()
    d = re.sub(r"^https?://(dx\.)?doi\.org/", "", d, flags=re.IGNORECASE)
    return d.strip()


def _parse_author_name(display_name: str) -> Author:
    parts = display_name.strip().split()
    if not parts:
        return Author(family="Anonim", given="")
    if len(parts) == 1:
        return Author(family=parts[0], given="")
    return Author(family=parts[-1], given=" ".join(parts[:-1]))


def verify_doi_crossref(
    client: httpx.Client,
    doi: str,
    mailto: str = "research@biu-draft-studio.local",
) -> dict | None:
    """Verify DOI resolution and extract authoritative bibliographic metadata from Crossref API."""
    clean_doi = _normalize_doi(doi)
    if not clean_doi:
        return None
    url = f"{CROSSREF_WORKS_URL}/{quote(clean_doi, safe='')}"
    headers = {"User-Agent": f"biu-draft-studio/1.0 (mailto:{mailto})"}
    try:
        resp = client.get(url, headers=headers, timeout=15.0)
        if resp.status_code != 200:
            return None
        msg = resp.json().get("message", {})
        authors: list[Author] = []
        for a in msg.get("author", []):
            fam = (a.get("family") or "").strip()
            giv = (a.get("given") or "").strip()
            if fam:
                authors.append(Author(family=fam, given=giv))
        year = None
        for key in ("published-print", "published-online", "issued", "created"):
            parts = msg.get(key, {}).get("date-parts", [])
            if parts and parts[0]:
                year = int(parts[0][0])
                break
        titles = msg.get("title") or []
        containers = msg.get("container-title") or []
        return {
            "doi": clean_doi,
            "title": _clean_jats_text(titles[0]) if titles else "",
            "authors": authors,
            "year": year,
            "journal": _clean_jats_text(containers[0]) if containers else "",
            "volume": str(msg.get("volume") or "").strip(),
            "issue": str(msg.get("issue") or "").strip(),
            "pages": str(msg.get("page") or "").strip(),
            "abstract": _clean_jats_text(msg.get("abstract") or ""),
            "url": f"https://doi.org/{clean_doi}",
        }
    except Exception:
        return None


def _query_openalex(
    client: httpx.Client,
    search_query: str,
    min_year: int,
    mailto: str,
    per_page: int = 25,
    strict_article: bool = True,
) -> list[dict]:
    flt = f"from_publication_date:{min_year}-01-01,has_doi:true,has_abstract:true"
    if strict_article:
        flt += ",type:article"
    params = {
        "search": search_query,
        "filter": flt,
        "sort": "relevance_score:desc",
        "per-page": str(per_page),
        "mailto": mailto,
    }
    headers = {"User-Agent": f"biu-draft-studio/1.0 (mailto:{mailto})"}
    try:
        resp = client.get(OPENALEX_WORKS_URL, params=params, headers=headers, timeout=20.0)
        if resp.status_code != 200:
            return []
        return resp.json().get("results", [])
    except Exception:
        return []


def harvest_references(
    query: str,
    min_sources: int = 5,
    max_sources: int = 8,
    max_age_years: int = 10,
    reference_year: int | None = None,
    mailto: str | None = None,
    client: httpx.Client | None = None,
) -> list[AcademicReference]:
    """Search OpenAlex and verify DOIs via Crossref within the max_age_years publication window."""
    effective_mailto = mailto or os.getenv("OPENALEX_MAILTO", "research@biu-draft-studio.local")
    ref_year = reference_year or datetime.now().year
    min_year = ref_year - max_age_years

    # Build query cascade: full query first, then comma-split subqueries if needed
    queries = [query.strip()]
    if "," in query:
        for part in query.split(","):
            p = part.strip()
            if p and p not in queries:
                queries.append(p)

    owns_client = client is None
    http = client or httpx.Client(follow_redirects=True)
    collected: list[AcademicReference] = []
    seen_dois: set[str] = set()
    seen_titles: set[str] = set()

    try:
        for strict in (True, False):
            for q in queries:
                if len(collected) >= max_sources:
                    break
                works = _query_openalex(
                    http,
                    search_query=q,
                    min_year=min_year,
                    mailto=effective_mailto,
                    per_page=25,
                    strict_article=strict,
                )
                for w in works:
                    if len(collected) >= max_sources:
                        break
                    doi = _normalize_doi(w.get("doi"))
                    if not doi or doi.lower() in seen_dois:
                        continue
                    title = _clean_jats_text(w.get("title") or "")
                    if not title or title.lower() in seen_titles:
                        continue

                    pub_year = w.get("publication_year")
                    if not pub_year or int(pub_year) < min_year or int(pub_year) > ref_year:
                        continue

                    abstract = reconstruct_openalex_abstract(w.get("abstract_inverted_index"))
                    oa_authors: list[Author] = []
                    for auth in w.get("authorships", []):
                        disp = (auth.get("author") or {}).get("display_name") or ""
                        if disp:
                            oa_authors.append(_parse_author_name(disp))

                    primary_loc = w.get("primary_location") or {}
                    source_obj = primary_loc.get("source") or {}
                    journal = _clean_jats_text(source_obj.get("display_name") or "")
                    biblio = w.get("biblio") or {}

                    cr = verify_doi_crossref(http, doi, mailto=effective_mailto)
                    if cr is None:
                        continue

                    final_authors = cr["authors"] or oa_authors
                    if not final_authors:
                        continue
                    final_year = cr["year"] or int(pub_year)
                    if final_year < min_year or final_year > ref_year:
                        continue
                    final_abstract = abstract or cr["abstract"]
                    if len(final_abstract) < 80:
                        continue
                    final_journal = cr["journal"] or journal or "Scientific Journal"

                    seen_dois.add(doi.lower())
                    seen_titles.add(title.lower())
                    collected.append(
                        AcademicReference(
                            title=cr["title"] or title,
                            authors=final_authors,
                            year=final_year,
                            journal=final_journal,
                            volume=cr["volume"] or str(biblio.get("volume") or ""),
                            issue=cr["issue"] or str(biblio.get("issue") or ""),
                            pages=cr["pages"]
                            or (
                                f"{biblio['first_page']}-{biblio['last_page']}"
                                if biblio.get("first_page") and biblio.get("last_page")
                                else ""
                            ),
                            doi=doi,
                            url=f"https://doi.org/{doi}",
                            abstract=final_abstract,
                            cited_by_count=int(w.get("cited_by_count") or 0),
                            verified_doi=True,
                            source_api="OpenAlex+Crossref",
                        )
                    )
            if len(collected) >= min_sources:
                break
    finally:
        if owns_client:
            http.close()

    return collected
