---
name: pdf-pure-template
description: >-
  Deconstructs academic or formatted PDF guidelines into 100% native Microsoft Word (.docx)
  templates with zero floating containers, global styles, native section breaks, inline images,
  native tables, and dual-mode [HUMAN] / {{ jinja }} placeholders. Use when converting PDF
  formatting guides or building pure OOXML templates in D:\tools\biu.
---

# PDF Pure Template Reconstruction Standard

Use this skill whenever deconstructing a PDF layout guide into `.docx` templates or verifying generated `.docx` outputs in `biu-draft-studio`.

## Strict Invariants (Non-Negotiable)

1. **Zero Floating Containers**
   - NEVER emit `<w:txbxContent>`, `<wp:anchor>`, `<v:shape>`, `<v:textbox>`, or `<w:framePr>`.
   - All images MUST use `<wp:inline>` via `paragraph.add_run().add_picture(...)`.
   - All multi-column layouts MUST use `WD_SECTION.CONTINUOUS` with `<w:cols>` XML, never side-by-side floating text boxes.
   - All key-value blocks and signature grids MUST use borderless native Word tables (`<w:tbl>`).

2. **Uniform Page Geometry & Native Section Breaks**
   - Audit every PDF page size first; normalize anomalies (e.g., US Letter pages mixed inside an A4 guide) to uniform A4 (`21.0 x 29.7 cm`) with standard margins (`4.0 cm` left, `3.0 cm` top/right/bottom).
   - Use `WD_SECTION.NEW_PAGE` with `is_linked_to_previous = False` for page numbering transitions:
     - Section 1 (Cover + Lembar Pengesahan): unnumbered.
     - Section 2 (Daftar Isi + Daftar Tabel): `<w:pgNumType w:fmt="lowerRoman" w:start="1"/>` (`i, ii...`).
     - Section 3 (Body chapters through Lampiran): `<w:pgNumType w:fmt="decimal" w:start="1"/>` (`1, 2...`).

3. **Global Named Styles & Dot Leaders**
   - Define global Word styles (`CoverTitle`, `CoverIdentity`, `ChapterHeading`, `SubHeading`, `SubSubHeading`, `BodyIndent`, `BodyPlain`, `TableCaption`, `Bibliography`) with Times New Roman typography and explicit line/paragraph spacing.
   - Use right-aligned tab stops with `WD_TAB_LEADER.DOTS` at `14.0 cm` for `DAFTAR ISI` and `DAFTAR TABEL`—never manual runs of periods.
   - Format `DAFTAR PUSTAKA` with true hanging indent (`left_indent=1.25 cm`, `first_line_indent=-1.25 cm`), `line_spacing=1.0`, `space_after=9 pt` (~1.5 inter-item), and genuine italic runs for journal/book titles.

4. **Instruction Callout & Rule Stripping**
   - Detect and exclude margin annotations, curly-brace/bracket callout boxes, and `Catatan Tambahan` meta-instructions from body content.
   - Extract numeric rules (margins, line spacing, minimum page counts, minimum reference counts, maximum reference age) into structured `FormatRules` metadata instead of leaving instructional text in the `.docx`.

5. **Dual-Mode Template Output**
   - `<stem>_HUMAN.docx`: Clean `[PLACEHOLDER]` slots for manual student/researcher editing.
   - `<stem>_JINJA.docx`: Valid `docxtpl` Jinja2 tags (`{{ var }}`, `{%p for ... %}`, `{%tr for ... %}`, `{{r rich_text }}`).

## Verification Step

Always run the structural OOXML audit after creating or rendering any `.docx`:

```powershell
D:\tools\biu\.venv\Scripts\python.exe D:\tools\biu\biu.py verify <path_to_file.docx>
```

Confirm:
- `txbx_count == 0`, `anchor_count == 0`, `vml_shape_count == 0`, `frame_pr_count == 0`
- Zero leaked instruction strings (`Jarak 3 cm`, `Spasi 1,0`, `Catatan Tambahan`)
- Zero unrendered `{{` or `{%` tags on drafted `.docx` outputs.
