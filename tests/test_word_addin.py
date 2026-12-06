"""Tests for DraftLab Microsoft Word Add-in: OOXML auditor, autofixer, fragments, manifest & endpoints."""

from __future__ import annotations

import base64
import io
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.shared import Cm
from fastapi.testclient import TestClient
from lxml import etree
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.citation_live.harvester import AcademicReference
from src.deconstructor.slot_synthesizer import verify_pure_docx
from src.web.app import app
from src.word_addin import audit_active_docx, autofix_active_docx

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
V_NS = "urn:schemas-microsoft-com:vml"


def _dummy_refs() -> list[AcademicReference]:
    return [
        AcademicReference(
            title=f"Soil Physical Dynamics and Porosity Study {i}",
            authors=[{"family": f"Peneliti{i}", "given": "Rina"}, {"family": "Sari", "given": "Dewi"}],
            year=2021 + (i % 4),
            journal="Geoderma" if i % 2 == 0 else "Jurnal Tanah Tropika",
            volume="412",
            issue="2",
            pages="15-28",
            doi=f"10.1016/j.geoderma.2023.20000{i}",
            url=f"https://doi.org/10.1016/j.geoderma.2023.20000{i}",
            abstract="Soil bulk density, particle density, and porosity govern water retention and root aeration.",
            source="openalex",
            verified_doi=True,
            language="en" if i % 2 == 0 else "id",
        )
        for i in range(1, 6)
    ]


def _build_dirty_student_docx() -> bytes:
    """Create a realistic messy .docx with Letter page, bad margins, floating textbox, wp:anchor image, callout, & citation issues."""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.59)  # US Letter width
    sec.page_height = Cm(27.94)  # US Letter height
    sec.left_margin = Cm(2.54)
    sec.top_margin = Cm(2.54)
    sec.right_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)

    doc.add_paragraph("PENDAHULUAN")
    doc.add_paragraph(
        "Pengamatan kerapatan isi tanah sangat dipengaruhi bahan organik (Rahman, 2022) dan struktur pori (Kusuma, 2023)."
    )
    doc.add_paragraph("Catatan tambahan: jarak 3 cm dari tepi kertas, spasi 1,5.")

    # Add a valid inline PNG first, then mutate its <wp:inline> into <wp:anchor> in XML below
    img_buf = io.BytesIO()
    Image.new("RGB", (80, 80), color=(31, 81, 63)).save(img_buf, format="PNG")
    img_buf.seek(0)
    doc.add_picture(img_buf, width=Cm(3.0))

    doc.add_paragraph("DAFTAR PUSTAKA")
    doc.add_paragraph("Rahman, A. 2022. Dinamika porositas tanah mineral. Jurnal Tanah Tropika 12(1): 1-10. https://doi.org/10.1234/jtt.2022.1")
    doc.add_paragraph("Nugroho, B. 2021. Sifat fisik gambut tropika. Jurnal Ilmu Tanah 9(2): 40-52.")

    raw_buf = io.BytesIO()
    doc.save(raw_buf)
    base_bytes = raw_buf.getvalue()

    # Mutate word/document.xml to inject <wp:anchor>, <mc:AlternateContent> textbox + VML fallback, and <w:framePr>
    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base_bytes), "r") as zin, zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                root = etree.fromstring(data)
                # Convert wp:inline -> wp:anchor
                for inline in list(root.iter(f"{{{WP_NS}}}inline")):
                    inline.tag = f"{{{WP_NS}}}anchor"
                    inline.set("behindDoc", "0")
                    inline.set("locked", "0")
                    inline.set("layoutInCell", "1")
                    inline.set("allowOverlap", "1")

                # Add framePr to first paragraph
                body = root.find(f"{{{W_NS}}}body")
                first_p = body.find(f"{{{W_NS}}}p")
                p_pr = etree.SubElement(first_p, f"{{{W_NS}}}pPr")
                etree.SubElement(p_pr, f"{{{W_NS}}}framePr", attrib={f"{{{W_NS}}}w": "2000"})

                # Inject AlternateContent floating textbox with Choice + Fallback VML duplicate
                txbx_xml = f"""
                <w:p xmlns:w="{W_NS}" xmlns:mc="{MC_NS}" xmlns:v="{V_NS}">
                  <w:r>
                    <mc:AlternateContent>
                      <mc:Choice Requires="wps">
                        <w:drawing>
                          <w:txbxContent>
                            <w:p><w:r><w:t>Teks penting di dalam floating textbox mahasiswa.</w:t></w:r></w:p>
                          </w:txbxContent>
                        </w:drawing>
                      </mc:Choice>
                      <mc:Fallback>
                        <w:pict>
                          <v:shape id="Shape1">
                            <v:textbox>
                              <w:txbxContent>
                                <w:p><w:r><w:t>Teks penting di dalam floating textbox mahasiswa.</w:t></w:r></w:p>
                              </w:txbxContent>
                            </v:textbox>
                          </v:shape>
                        </w:pict>
                      </mc:Fallback>
                    </mc:AlternateContent>
                  </w:r>
                </w:p>
                """
                body.insert(2, etree.fromstring(txbx_xml))
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, data)

    return out_buf.getvalue()


def test_audit_and_autofix_active_docx_recovers_text_converts_anchor_and_passes_pure_ooxml(tmp_path: Path) -> None:
    dirty_bytes = _build_dirty_student_docx()
    before = audit_active_docx(dirty_bytes, filename="laporan_kotor.docx")

    assert before["ooxml_passed"] is False
    assert before["can_autofix_ooxml"] is True
    assert before["ooxml"]["txbx_count"] >= 1
    assert before["ooxml"]["anchor_count"] == 1
    assert before["ooxml"]["vml_shape_count"] >= 1
    assert before["ooxml"]["frame_pr_count"] >= 1
    assert any(not s["is_a4_4333"] for s in before["ooxml"]["sections_audit"])
    assert len(before["ooxml"]["leaked_callouts"]) >= 1
    assert any("Teks penting di dalam floating textbox" in s for s in before["trapped_textbox_snippets"])

    # Citation audit assertions
    assert before["citations"]["has_bibliography_section"] is True
    assert any(o["author"] == "Kusuma" and o["year"] == "2023" for o in before["citations"]["orphan_citations"])
    assert any("Nugroho" in u for u in before["citations"]["uncited_bibliography"])
    assert any("Nugroho" in m for m in before["citations"]["entries_missing_doi"])

    # Run non-destructive autofix
    fixed = autofix_active_docx(dirty_bytes, filename="laporan_kotor.docx")
    after = fixed["after_audit"]
    assert after["ooxml_passed"] is True
    assert after["floating_total"] == 0
    assert after["ooxml"]["txbx_count"] == 0
    assert after["ooxml"]["anchor_count"] == 0
    assert after["ooxml"]["vml_shape_count"] == 0
    assert after["ooxml"]["frame_pr_count"] == 0
    assert after["ooxml"]["inline_image_count"] >= 1
    assert after["ooxml"]["leaked_callouts"] == []
    assert all(s["is_a4_4333"] for s in after["ooxml"]["sections_audit"])

    # Confirm saved fixed file passes verify_pure_docx and rescued textbox text appears ONCE (not duplicated!)
    out_file = tmp_path / "fixed.docx"
    out_file.write_bytes(fixed["fixed_bytes"])
    v = verify_pure_docx(out_file, is_template=False)
    assert v.passed is True

    doc = Document(str(out_file))
    all_text = "\n".join(p.text for p in doc.paragraphs)
    assert all_text.count("Teks penting di dalam floating textbox mahasiswa.") == 1
    assert "Catatan tambahan: jarak 3 cm" not in all_text


def test_word_addin_ui_manifest_icons_and_api_endpoints(tmp_path: Path) -> None:
    client = TestClient(app)

    # 1. Task Pane HTML + CSP iframe headers + zero "BIU" text
    r_pane = client.get("/word-addin")
    assert r_pane.status_code == 200
    assert "office.js" in r_pane.text
    assert "panelTemplate" in r_pane.text
    assert "panelDraft" in r_pane.text
    assert "panelAudit" in r_pane.text
    assert not re.search(r"\bbiu\b", r_pane.text, re.IGNORECASE)
    assert "frame-ancestors" in r_pane.headers.get("Content-Security-Policy", "")

    # 2. Manifest XML validity & Windows 1-Click .cmd installer
    r_man = client.get("/word-addin/manifest.xml")
    assert r_man.status_code == 200
    assert "xml" in r_man.headers.get("content-type", "").lower()
    man_root = ET.fromstring(r_man.text)
    assert man_root.tag.endswith("OfficeApp")
    assert 'DefaultValue="DraftLab"' in r_man.text
    assert "/word-addin" in r_man.text

    r_cmd = client.get("/word-addin/install-windows.cmd")
    assert r_cmd.status_code == 200
    assert "TrustedCatalogs" in r_cmd.text
    assert "draftlab-word-manifest.xml" in r_cmd.text
    assert "start \"\" winword" in r_cmd.text

    # 3. Office Add-in PNG icons
    for sz in (16, 32, 64, 80):
        r_ic = client.get(f"/static/word-addin/icon-{sz}.png")
        assert r_ic.status_code == 200
        assert r_ic.content.startswith(b"\x89PNG")

    # 4. Template base64 endpoint
    r_tpl = client.post("/api/word/template-base64", data={"template_stem": "FORMAT_FISTAN", "variant": "human"})
    assert r_tpl.status_code == 200, r_tpl.text
    j_tpl = r_tpl.json()
    tpl_bytes = base64.b64decode(j_tpl["base64_docx"])
    tpl_path = tmp_path / "tpl_out.docx"
    tpl_path.write_bytes(tpl_bytes)
    assert verify_pure_docx(tpl_path, is_template=True).passed is True

    # 5. Audit & Autofix endpoints using base64 payload (same as Office.js getFileAsync)
    dirty_b64 = base64.b64encode(_build_dirty_student_docx()).decode("ascii")
    r_aud = client.post("/api/word/audit", data={"base64_docx": dirty_b64, "filename": "aktif.docx"})
    assert r_aud.status_code == 200, r_aud.text
    assert r_aud.json()["ooxml_passed"] is False

    r_fix = client.post("/api/word/autofix", data={"base64_docx": dirty_b64, "filename": "aktif.docx"})
    assert r_fix.status_code == 200, r_fix.text
    j_fix = r_fix.json()
    assert j_fix["after_audit"]["ooxml_passed"] is True
    assert j_fix["after_audit"]["floating_total"] == 0
    assert base64.b64decode(j_fix["fixed_base64"]).startswith(b"PK")

    # 6. Cursor citation snippet endpoint
    with patch("src.web.app.harvest_references", return_value=_dummy_refs()):
        r_cite = client.post("/api/word/cite-snippet", json={"query": "soil bulk density", "min_sources": 5})
    assert r_cite.status_code == 200, r_cite.text
    j_cite = r_cite.json()
    assert j_cite["count"] == 5
    assert "<w:i/>" in j_cite["combined_bib_ooxml"]
    ET.fromstring(j_cite["combined_bib_ooxml"])

    # 7. Draft base64 endpoint
    with patch("src.drafter.synthesizer.harvest_references", return_value=_dummy_refs()):
        r_dr = client.post(
            "/api/word/draft-base64",
            data={
                "template_stem": "FORMAT_FISTAN",
                "llm_provider": "fallback",
                "judul_laporan": "LAPORAN UJI WORD ADDIN",
                "nama": "ANDI PRATAMA",
                "nim": "2310512110888",
                "kelompok": "KELOMPOK 3",
                "data_pengamatan": "Tanah mineral kasar: BD 1.48, PD 2.65, Porositas 44.15",
            },
        )
    assert r_dr.status_code == 200, r_dr.text
    j_dr = r_dr.json()
    assert j_dr["docx_verification"]["passed"] is True
    assert j_dr["citation_sync"]["synced"] is True
    dr_path = tmp_path / "draft_word.docx"
    dr_path.write_bytes(base64.b64decode(j_dr["base64_docx"]))
    assert verify_pure_docx(dr_path, is_template=False).passed is True
