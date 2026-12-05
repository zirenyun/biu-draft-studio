"""Live Academic Citation Engine: OpenAlex + Crossref DOI verification & Indonesian formatter."""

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

__all__ = [
    "AcademicReference",
    "Author",
    "CitationSyncReport",
    "assign_in_text_keys",
    "build_docxtpl_richtext_bib",
    "format_bibliography_parts",
    "harvest_references",
    "reconstruct_openalex_abstract",
    "verify_citation_sync",
    "verify_doi_crossref",
]
