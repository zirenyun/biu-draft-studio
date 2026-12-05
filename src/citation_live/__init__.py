"""Live Academic Citation Engine: Deep Research Pipeline (OpenAlex + S2 + DOAJ + Snowball + Crossref + OA PDF)."""

from .deep_reader import (
    enrich_references_with_full_text,
    extract_abstract_key_finding,
    extract_oa_pdf_evidence,
)
from .formatter import (
    CitationSyncReport,
    assign_in_text_keys,
    build_docxtpl_richtext_bib,
    format_bibliography_parts,
    verify_citation_sync,
)
from .harvester import (
    AcademicReference,
    Author,
    harvest_references,
    reconstruct_openalex_abstract,
    verify_doi_crossref,
)
from .query_planner import plan_bilingual_queries

__all__ = [
    "AcademicReference",
    "Author",
    "CitationSyncReport",
    "assign_in_text_keys",
    "build_docxtpl_richtext_bib",
    "enrich_references_with_full_text",
    "extract_abstract_key_finding",
    "extract_oa_pdf_evidence",
    "format_bibliography_parts",
    "harvest_references",
    "plan_bilingual_queries",
    "reconstruct_openalex_abstract",
    "verify_citation_sync",
    "verify_doi_crossref",
]
