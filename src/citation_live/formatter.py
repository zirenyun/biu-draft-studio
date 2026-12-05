"""Indonesian academic citation formatter, RichText bibliography builder, and 100% sync checker."""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from docxtpl import RichText

from .harvester import AcademicReference, Author


@dataclass
class CitationSyncReport:
    total_references: int
    cited_count: int
    uncited_refs: list[str] = field(default_factory=list)
    orphan_citations: list[str] = field(default_factory=list)
    synced: bool = False


def _initials(given: str) -> str:
    tokens = [t.strip("., ") for t in given.replace("-", " ").split() if t.strip("., ")]
    if not tokens:
        return ""
    return " ".join(f"{t[0].upper()}." for t in tokens)


def format_author_inverted(author: Author) -> str:
    init = _initials(author.given)
    return f"{author.family}, {init}" if init else author.family


def format_author_normal(author: Author) -> str:
    init = _initials(author.given)
    return f"{init} {author.family}" if init else author.family


def format_authors_list(authors: list[Author]) -> str:
    if not authors:
        return "Anonim"
    if len(authors) == 1:
        return format_author_inverted(authors[0])
    if len(authors) == 2:
        return f"{format_author_inverted(authors[0])} dan {format_author_normal(authors[1])}"
    head = [format_author_inverted(authors[0])] + [format_author_normal(a) for a in authors[1:-1]]
    return f"{', '.join(head)} dan {format_author_normal(authors[-1])}"


def assign_in_text_keys(refs: list[AcademicReference]) -> list[AcademicReference]:
    """Sort references alphabetically by first author and assign unique (Author, Year) keys."""
    sorted_refs = sorted(
        refs,
        key=lambda r: (
            (r.authors[0].family.lower() if r.authors else "zzz"),
            r.year,
            r.title.lower(),
        ),
    )

    counts: dict[tuple[str, int], int] = {}
    base_labels: list[tuple[str, int]] = []
    for ref in sorted_refs:
        if len(ref.authors) == 1:
            lead = ref.authors[0].family
        elif len(ref.authors) == 2:
            lead = f"{ref.authors[0].family} dan {ref.authors[1].family}"
        elif len(ref.authors) >= 3:
            lead = f"{ref.authors[0].family} et al."
        else:
            lead = "Anonim"
        key = (lead, ref.year)
        counts[key] = counts.get(key, 0) + 1
        base_labels.append(key)

    seen_seq: dict[tuple[str, int], int] = {}
    for ref, key in zip(sorted_refs, base_labels):
        lead, yr = key
        if counts[key] > 1:
            idx = seen_seq.get(key, 0)
            seen_seq[key] = idx + 1
            suffix = chr(ord("a") + idx)
            ref.in_text_key = f"({lead}, {yr}{suffix})"
        else:
            ref.in_text_key = f"({lead}, {yr})"
    return sorted_refs


def format_bibliography_parts(ref: AcademicReference) -> dict[str, str]:
    """Format bibliography item in Indonesian academic style (matching FISTAN page 11)."""
    authors_str = format_authors_list(ref.authors).rstrip(".")
    year_str = str(ref.year)
    m_suffix = re.search(r"(\d{4}[a-z])\)$", ref.in_text_key or "")
    if m_suffix:
        year_str = m_suffix.group(1)

    title = ref.title.rstrip(".")
    prefix = f"{authors_str}. {year_str}. {title}. "
    italic_part = (ref.journal or "Scientific Journal").strip()

    vol_issue = ""
    if ref.volume and ref.issue:
        vol_issue = f" {ref.volume}({ref.issue})"
    elif ref.volume:
        vol_issue = f" {ref.volume}"

    pages_part = f": {ref.pages}" if ref.pages else ""
    doi_part = f" https://doi.org/{ref.doi}" if ref.doi else ""
    suffix = f"{vol_issue}{pages_part}.{doi_part}".strip()
    if suffix and not suffix.startswith("."):
        suffix = " " + suffix if vol_issue or pages_part else f".{doi_part}"

    plain = f"{prefix}{italic_part}{suffix}".replace("..", ".")
    return {
        "prefix": prefix,
        "italic_part": italic_part,
        "suffix": suffix,
        "plain_text": plain,
    }


def build_docxtpl_richtext_bib(ref: AcademicReference) -> RichText:
    """Create a docxtpl RichText object with Times New Roman 12pt and italicized journal title."""
    parts = format_bibliography_parts(ref)
    rt = RichText()
    rt.add(parts["prefix"], font="Times New Roman", size=24)  # 24 half-pts = 12pt
    rt.add(parts["italic_part"], font="Times New Roman", size=24, italic=True)
    if parts["suffix"]:
        rt.add(parts["suffix"], font="Times New Roman", size=24)
    return rt


def verify_citation_sync(prose_texts: list[str], refs: list[AcademicReference]) -> CitationSyncReport:
    """Verify 100% two-way sync between in-text citations and Daftar Pustaka."""
    combined = "\n".join(prose_texts)
    expected_keys = [r.in_text_key for r in refs if r.in_text_key]
    uncited: list[str] = []

    for key in expected_keys:
        if key in combined:
            continue
        # Also allow narrative citation like: Author (Year)
        inner = key.strip("()")
        if "," in inner:
            lead, yr = [p.strip() for p in inner.rsplit(",", 1)]
            narrative = f"{lead} ({yr})"
            if narrative in combined:
                continue
        uncited.append(key)

    # Check for orphan parenthetical citations like (Smith, 2021) or (Smith et al., 2021a)
    found_parens = re.findall(r"\(([A-Z][A-Za-z\-\'\s\.]+?,\s*\d{4}[a-z]?)\)", combined)
    known_inners = {k.strip("()") for k in expected_keys}
    orphans: list[str] = []
    for match in found_parens:
        norm = re.sub(r"\s+", " ", match).strip()
        if norm not in known_inners:
            orphans.append(f"({norm})")

    cited_count = len(expected_keys) - len(uncited)
    return CitationSyncReport(
        total_references=len(expected_keys),
        cited_count=cited_count,
        uncited_refs=uncited,
        orphan_citations=sorted(set(orphans)),
        synced=(len(uncited) == 0 and len(orphans) == 0 and len(expected_keys) > 0),
    )
