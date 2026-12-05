"""PDF Pure Template Engine: profile PDF guidelines and build zero-floating .docx templates."""

from .profiler import (
    DocumentProfile,
    ExtractedLogo,
    FormatRules,
    PageAudit,
    TableSpec,
    TOCItem,
    TypographyProfile,
    profile_pdf,
    save_profile_json,
)
from .slot_synthesizer import (
    DeconstructResult,
    VerificationReport,
    deconstruct_pdf_to_templates,
    verify_pure_docx,
)

__all__ = [
    "DeconstructResult",
    "DocumentProfile",
    "ExtractedLogo",
    "FormatRules",
    "PageAudit",
    "TOCItem",
    "TableSpec",
    "TypographyProfile",
    "VerificationReport",
    "deconstruct_pdf_to_templates",
    "profile_pdf",
    "save_profile_json",
    "verify_pure_docx",
]
