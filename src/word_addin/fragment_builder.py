"""Word cursor-insertable citation & bibliography OOXML fragment builder."""

from __future__ import annotations

from typing import Any
from xml.sax.saxutils import escape

from src.citation_live.formatter import format_bibliography_parts
from src.citation_live.harvester import AcademicReference


def _build_bib_paragraph_xml(parts: dict[str, str]) -> str:
    prefix = escape(parts["prefix"])
    italic_part = escape(parts["italic_part"])
    suffix = escape(parts["suffix"])
    runs = (
        f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
        f'<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>'
        f'<w:t xml:space="preserve">{prefix}</w:t></w:r>'
        f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
        f'<w:i/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>'
        f'<w:t xml:space="preserve">{italic_part}</w:t></w:r>'
    )
    if suffix:
        runs += (
            f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
            f'<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>'
            f'<w:t xml:space="preserve">{suffix}</w:t></w:r>'
        )
    return (
        "<w:p>"
        '<w:pPr><w:spacing w:after="120" w:line="240" w:lineRule="auto"/>'
        '<w:ind w:left="720" w:hanging="720"/>'
        '<w:jc w:val="both"/></w:pPr>'
        f"{runs}"
        "</w:p>"
    )


def _wrap_flat_opc_ooxml(paragraphs_xml: str) -> str:
    """Wrap WordprocessingML paragraphs in a minimal valid Flat OPC package for Office.js insertOoxml."""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<?mso-application progid="Word.Document"?>'
        '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
        '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">'
        "<pkg:xmlData>"
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
        "</pkg:xmlData>"
        "</pkg:part>"
        '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">'
        "<pkg:xmlData>"
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{paragraphs_xml}</w:body>"
        "</w:document>"
        "</pkg:xmlData>"
        "</pkg:part>"
        "</pkg:package>"
    )


def build_citation_fragments(refs: list[AcademicReference]) -> dict[str, Any]:
    """Return per-reference and combined cursor-insertable citations & Flat OPC OOXML bibliography."""
    items: list[dict[str, Any]] = []
    all_p_xml: list[str] = []

    for ref in refs:
        parts = format_bibliography_parts(ref)
        p_xml = _build_bib_paragraph_xml(parts)
        all_p_xml.append(p_xml)
        items.append(
            {
                "in_text_key": ref.in_text_key,
                "title": ref.title,
                "year": ref.year,
                "journal": ref.journal,
                "doi": ref.doi,
                "url": ref.url,
                "language": ref.language,
                "evidence_level": ref.evidence_level,
                "plain_bibliography": parts["plain_text"],
                "bib_parts": parts,
                "bib_ooxml": _wrap_flat_opc_ooxml(p_xml),
            }
        )

    combined_keys = "; ".join(r.in_text_key.strip("()") for r in refs if r.in_text_key)
    combined_in_text = f"({combined_keys})" if combined_keys else ""

    return {
        "count": len(items),
        "combined_in_text": combined_in_text,
        "combined_bib_plain": "\n".join(i["plain_bibliography"] for i in items),
        "combined_bib_ooxml": _wrap_flat_opc_ooxml("".join(all_p_xml)) if all_p_xml else "",
        "items": items,
    }
