"""Microsoft Word Add-in backend engine: active .docx audit, Pure OOXML autofix, and cursor fragments."""

from .auditor import audit_active_docx
from .fixer import autofix_active_docx
from .fragment_builder import build_citation_fragments

__all__ = [
    "audit_active_docx",
    "autofix_active_docx",
    "build_citation_fragments",
]
