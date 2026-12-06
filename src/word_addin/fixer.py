"""Non-destructive Pure OOXML auto-fixer for active Microsoft Word documents."""

from __future__ import annotations

import base64
import copy
import io
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

from src.deconstructor.slot_synthesizer import FORBIDDEN_CALLOUT_STRINGS
from .auditor import audit_active_docx

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
V_NS = "urn:schemas-microsoft-com:vml"

# Exact A4 (21.0 x 29.7 cm) and 4-3-3-3 cm margins in OOXML twips (1 cm = 566.929 twips)
A4_W_TWIPS = "11906"
A4_H_TWIPS = "16838"
MAR_LEFT_4CM = "2268"
MAR_3CM = "1701"
MAR_HDR_FTR = "708"


def _qn(ns: str, local: str) -> str:
    return f"{{{ns}}}{local}"


def _convert_anchor_to_inline(anchor: etree._Element) -> etree._Element:
    """Convert a DrawingML <wp:anchor> into a strict schema-ordered <wp:inline>."""
    inline = etree.Element(
        _qn(WP_NS, "inline"),
        attrib={"distT": "0", "distB": "0", "distL": "0", "distR": "0"},
    )
    ordered_tags = (
        _qn(WP_NS, "extent"),
        _qn(WP_NS, "effectExtent"),
        _qn(WP_NS, "docPr"),
        _qn(WP_NS, "cNvGraphicFramePr"),
        _qn(A_NS, "graphic"),
    )
    for tag in ordered_tags:
        child = anchor.find(tag)
        if child is not None:
            inline.append(copy.deepcopy(child))
    return inline


def _extract_clean_paragraphs_from_txbx(container: etree._Element) -> list[etree._Element]:
    """Extract non-empty native <w:p> copies from the first <w:txbxContent> inside container."""
    txbx = container.find(f".//{_qn(W_NS, 'txbxContent')}")
    if txbx is None:
        return []
    out: list[etree._Element] = []
    for p in txbx.findall(_qn(W_NS, "p")):
        p_copy = copy.deepcopy(p)
        for fp in p_copy.findall(f".//{_qn(W_NS, 'framePr')}"):
            parent = fp.getparent()
            if parent is not None:
                parent.remove(fp)
        txt = "".join(p_copy.itertext()).strip()
        if txt:
            out.append(p_copy)
    return out


def _strip_empty_parent_run(el: etree._Element) -> None:
    parent = el.getparent()
    if parent is None:
        return
    parent.remove(el)
    if parent.tag == _qn(W_NS, "r"):
        remaining = [c for c in parent if c.tag != _qn(W_NS, "rPr")]
        if not remaining:
            gp = parent.getparent()
            if gp is not None:
                gp.remove(parent)


def _insert_paragraphs_after(host_p: etree._Element, new_paras: list[etree._Element]) -> None:
    parent = host_p.getparent()
    if parent is None or not new_paras:
        return
    idx = list(parent).index(host_p)
    for offset, np in enumerate(new_paras, start=1):
        parent.insert(idx + offset, np)


def _fix_xml_part(xml_bytes: bytes, is_main_document: bool, stats: dict[str, int]) -> bytes:
    root = etree.fromstring(xml_bytes)

    # 1. Handle mc:AlternateContent first (prevents duplicating Choice + Fallback textboxes/shapes)
    for ac in list(root.iter(_qn(MC_NS, "AlternateContent"))):
        host_p = None
        for anc in ac.iterancestors():
            if anc.tag == _qn(W_NS, "p"):
                host_p = anc
                break

        choice = ac.find(_qn(MC_NS, "Choice"))
        fallback = ac.find(_qn(MC_NS, "Fallback"))
        has_txbx = ac.find(f".//{_qn(W_NS, 'txbxContent')}") is not None or ac.find(f".//{_qn(V_NS, 'textbox')}") is not None

        if has_txbx:
            source = choice if (choice is not None and choice.find(f".//{_qn(W_NS, 'txbxContent')}") is not None) else (fallback if fallback is not None else ac)
            rescued = _extract_clean_paragraphs_from_txbx(source)
            if host_p is not None and rescued:
                _insert_paragraphs_after(host_p, rescued)
            _strip_empty_parent_run(ac)
            stats["unwrapped_textboxes"] += 1
            continue

        # Floating image wrapped in AlternateContent: unwrap Choice drawing and convert anchor -> inline
        if choice is not None:
            anchor = choice.find(f".//{_qn(WP_NS, 'anchor')}")
            if anchor is not None and anchor.find(f".//{_qn(A_NS, 'graphic')}") is not None:
                drawing = etree.Element(_qn(W_NS, "drawing"))
                drawing.append(_convert_anchor_to_inline(anchor))
                ac_parent = ac.getparent()
                if ac_parent is not None:
                    pos = list(ac_parent).index(ac)
                    ac_parent.remove(ac)
                    ac_parent.insert(pos, drawing)
                    stats["converted_anchors"] += 1
                continue

        # Fallback VML shape without useful drawing -> remove cleanly
        if ac.find(f".//{_qn(V_NS, 'shape')}") is not None and ac.find(f".//{_qn(WP_NS, 'inline')}") is None:
            _strip_empty_parent_run(ac)
            stats["removed_vml_shapes"] += 1

    # 2. Handle standalone <w:drawing> elements (textboxes or floating anchors)
    for drawing in list(root.iter(_qn(W_NS, "drawing"))):
        if drawing.getparent() is None:
            continue
        host_p = None
        for anc in drawing.iterancestors():
            if anc.tag == _qn(W_NS, "p"):
                host_p = anc
                break

        if drawing.find(f".//{_qn(W_NS, 'txbxContent')}") is not None:
            rescued = _extract_clean_paragraphs_from_txbx(drawing)
            if host_p is not None and rescued:
                _insert_paragraphs_after(host_p, rescued)
            _strip_empty_parent_run(drawing)
            stats["unwrapped_textboxes"] += 1
            continue

        anchor = drawing.find(_qn(WP_NS, "anchor"))
        if anchor is not None:
            if anchor.find(f".//{_qn(A_NS, 'graphic')}") is not None:
                inline = _convert_anchor_to_inline(anchor)
                drawing.remove(anchor)
                drawing.append(inline)
                stats["converted_anchors"] += 1
            else:
                _strip_empty_parent_run(drawing)
                stats["converted_anchors"] += 1

    # 3. Handle standalone VML <w:pict> / <v:shape> / <v:textbox>
    for pict in list(root.iter(_qn(W_NS, "pict"))):
        if pict.getparent() is None:
            continue
        host_p = None
        for anc in pict.iterancestors():
            if anc.tag == _qn(W_NS, "p"):
                host_p = anc
                break
        rescued = _extract_clean_paragraphs_from_txbx(pict)
        if host_p is not None and rescued:
            _insert_paragraphs_after(host_p, rescued)
            stats["unwrapped_textboxes"] += 1
        _strip_empty_parent_run(pict)
        stats["removed_vml_shapes"] += 1

    for v_tag in (_qn(V_NS, "shape"), _qn(V_NS, "textbox")):
        for vel in list(root.iter(v_tag)):
            parent = vel.getparent()
            if parent is not None:
                parent.remove(vel)
                stats["removed_vml_shapes"] += 1

    # 4. Strip all <w:framePr>
    for fp in list(root.iter(_qn(W_NS, "framePr"))):
        parent = fp.getparent()
        if parent is not None:
            parent.remove(fp)
            stats["removed_frame_pr"] += 1

    if is_main_document:
        # 5. Enforce uniform A4 (21.0 x 29.7 cm) & 4-3-3-3 cm margins on every <w:sectPr>
        for sect_pr in root.iter(_qn(W_NS, "sectPr")):
            pg_sz = sect_pr.find(_qn(W_NS, "pgSz"))
            if pg_sz is None:
                pg_sz = etree.Element(_qn(W_NS, "pgSz"))
                sect_pr.append(pg_sz)
            old_w = pg_sz.get(_qn(W_NS, "w"))
            old_h = pg_sz.get(_qn(W_NS, "h"))
            pg_sz.set(_qn(W_NS, "w"), A4_W_TWIPS)
            pg_sz.set(_qn(W_NS, "h"), A4_H_TWIPS)
            if _qn(W_NS, "orient") in pg_sz.attrib:
                del pg_sz.attrib[_qn(W_NS, "orient")]

            pg_mar = sect_pr.find(_qn(W_NS, "pgMar"))
            if pg_mar is None:
                pg_mar = etree.Element(_qn(W_NS, "pgMar"))
                sect_pr.append(pg_mar)
            old_mar = (
                pg_mar.get(_qn(W_NS, "left")),
                pg_mar.get(_qn(W_NS, "top")),
                pg_mar.get(_qn(W_NS, "right")),
                pg_mar.get(_qn(W_NS, "bottom")),
            )
            pg_mar.set(_qn(W_NS, "left"), MAR_LEFT_4CM)
            pg_mar.set(_qn(W_NS, "top"), MAR_3CM)
            pg_mar.set(_qn(W_NS, "right"), MAR_3CM)
            pg_mar.set(_qn(W_NS, "bottom"), MAR_3CM)
            if _qn(W_NS, "header") not in pg_mar.attrib:
                pg_mar.set(_qn(W_NS, "header"), MAR_HDR_FTR)
            if _qn(W_NS, "footer") not in pg_mar.attrib:
                pg_mar.set(_qn(W_NS, "footer"), MAR_HDR_FTR)
            if _qn(W_NS, "gutter") not in pg_mar.attrib:
                pg_mar.set(_qn(W_NS, "gutter"), "0")

            if (old_w, old_h) != (A4_W_TWIPS, A4_H_TWIPS) or old_mar != (
                MAR_LEFT_4CM,
                MAR_3CM,
                MAR_3CM,
                MAR_3CM,
            ):
                stats["normalized_sections"] += 1

        # 6. Strip leaked short instructional callout paragraphs (never delete paragraphs with sectPr)
        body = root.find(_qn(W_NS, "body"))
        if body is not None:
            for p in list(body.findall(_qn(W_NS, "p"))):
                p_pr = p.find(_qn(W_NS, "pPr"))
                if p_pr is not None and p_pr.find(_qn(W_NS, "sectPr")) is not None:
                    continue
                txt = " ".join("".join(p.itertext()).split()).strip()
                if not txt or len(txt) > 220:
                    continue
                low = txt.lower()
                if any(s in low for s in FORBIDDEN_CALLOUT_STRINGS):
                    body.remove(p)
                    stats["removed_callouts"] += 1

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def autofix_active_docx(docx_bytes: bytes, filename: str = "active.docx") -> dict[str, Any]:
    """Repair OOXML violations non-destructively and return before/after audit + base64 .docx."""
    before_audit = audit_active_docx(docx_bytes, filename=filename)

    stats = {
        "unwrapped_textboxes": 0,
        "converted_anchors": 0,
        "removed_vml_shapes": 0,
        "removed_frame_pr": 0,
        "normalized_sections": 0,
        "removed_callouts": 0,
    }

    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(docx_bytes), "r") as zin, zipfile.ZipFile(
        out_buf, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            is_main = item.filename == "word/document.xml"
            is_hf = (item.filename.startswith("word/header") or item.filename.startswith("word/footer")) and item.filename.endswith(".xml")
            if is_main or is_hf:
                raw = _fix_xml_part(raw, is_main_document=is_main, stats=stats)
            zout.writestr(item, raw)

    fixed_bytes = out_buf.getvalue()
    stem = Path(filename or "dokumen").stem
    fixed_filename = f"{stem}_PURE_FIXED.docx"
    after_audit = audit_active_docx(fixed_bytes, filename=fixed_filename)

    changes_applied: list[str] = []
    if stats["unwrapped_textboxes"]:
        changes_applied.append(f"Membongkar {stats['unwrapped_textboxes']} text box mengambang ke paragraf native inline.")
    if stats["converted_anchors"]:
        changes_applied.append(f"Mengonversi {stats['converted_anchors']} objek/gambar wp:anchor menjadi wp:inline.")
    if stats["removed_vml_shapes"]:
        changes_applied.append(f"Membersihkan {stats['removed_vml_shapes']} elemen VML lawas.")
    if stats["removed_frame_pr"]:
        changes_applied.append(f"Menghapus {stats['removed_frame_pr']} atribut w:framePr.")
    if stats["normalized_sections"]:
        changes_applied.append(f"Menyeragamkan {stats['normalized_sections']} section ke A4 (21.0 x 29.7 cm) margin 4-3-3-3 cm.")
    if stats["removed_callouts"]:
        changes_applied.append(f"Menghapus {stats['removed_callouts']} paragraf callout instruksi panduan.")
    if not changes_applied:
        changes_applied.append("Dokumen sudah memenuhi standar Pure OOXML dan margin A4 4-3-3-3 cm.")

    return {
        "fixed_bytes": fixed_bytes,
        "fixed_base64": base64.b64encode(fixed_bytes).decode("ascii"),
        "fixed_filename": fixed_filename,
        "before_audit": before_audit,
        "after_audit": after_audit,
        "changes_applied": changes_applied,
        "stats": stats,
    }
