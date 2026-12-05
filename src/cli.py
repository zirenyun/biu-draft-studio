"""Rich CLI for DraftLab: deconstruct, harvest, draft, verify, serve."""

from __future__ import annotations

import argparse
from pathlib import Path

from rich.console import Console
from rich.panel import Panel
from rich.table import Table

from src.citation_live.formatter import assign_in_text_keys, format_bibliography_parts
from src.citation_live.harvester import harvest_references
from src.deconstructor.slot_synthesizer import deconstruct_pdf_to_templates, verify_pure_docx
from src.drafter.synthesizer import DraftRequest, synthesize_draft
from src.web.app import ASSETS_DIR, OUTPUTS_DIR, TEMPLATES_OUT_DIR, run_server

console = Console()


def _cmd_deconstruct(args: argparse.Namespace) -> int:
    pdf_path = Path(args.pdf_path)
    if not pdf_path.exists():
        console.print(f"[red]File tidak ditemukan:[/red] {pdf_path}")
        return 1

    res = deconstruct_pdf_to_templates(
        pdf_path=pdf_path,
        out_dir=Path(args.out_dir),
        assets_dir=ASSETS_DIR,
        stem_override=args.stem,
    )
    hv = res.human_verification
    jv = res.jinja_verification
    tbl = Table(title=f"Hasil Dekonstruksi: {res.profile.slug}")
    tbl.add_column("Metrik")
    tbl.add_column("Nilai")
    tbl.add_row("Mode Terdeteksi", res.profile.mode)
    tbl.add_row("Total Halaman PDF", str(res.profile.total_pages))
    tbl.add_row("Anomali Kertas PDF", ", ".join(res.profile.paper_anomalies) or "Tidak ada")
    tbl.add_row("Callout Instruksi Dibersihkan", str(res.profile.stripped_callout_count))
    tbl.add_row("Template HUMAN", res.human_docx_path)
    tbl.add_row("Template JINJA", res.jinja_docx_path)
    tbl.add_row("Floating Box (HUMAN / JINJA)", f"{hv.txbx_count + hv.anchor_count} / {jv.txbx_count + jv.anchor_count}")
    tbl.add_row("Inline Images (HUMAN / JINJA)", f"{hv.inline_image_count} / {jv.inline_image_count}")
    tbl.add_row("Native Tables (HUMAN / JINJA)", f"{hv.native_table_count} / {jv.native_table_count}")
    tbl.add_row("Status Verifikasi", "[green]LULUS[/green]" if (hv.passed and jv.passed) else "[red]GAGAL[/red]")
    console.print(tbl)
    return 0 if (hv.passed and jv.passed) else 2


def _cmd_harvest(args: argparse.Namespace) -> int:
    refs = harvest_references(
        query=args.query,
        min_sources=args.min_sources,
        max_sources=max(args.min_sources + 2, 7),
        max_age_years=args.max_age,
        deep_read_oa=not args.fast,
    )
    refs = assign_in_text_keys(refs)
    tbl = Table(title=f"Referensi Ilmiah Live ({len(refs)} Terverifikasi DOI)")
    tbl.add_column("Sitasi Teks", style="cyan")
    tbl.add_column("Bahasa")
    tbl.add_column("Kedalaman")
    tbl.add_column("Tahun")
    tbl.add_column("Judul & Jurnal")
    tbl.add_column("DOI")
    for r in refs:
        depth = "Full-Text OA" if r.evidence_level == "full_text_oa" else "Abstrak"
        tbl.add_row(r.in_text_key, r.language.upper(), depth, str(r.year), f"{r.title[:62]}... ({r.journal})", r.doi)
    console.print(tbl)
    for r in refs:
        console.print(f"• {format_bibliography_parts(r)['plain_text']}")
    return 0


def _cmd_draft(args: argparse.Namespace) -> int:
    out_path = Path(args.out) if args.out else None
    prosedur_custom = ""
    if getattr(args, "prosedur_file", ""):
        p_file = Path(args.prosedur_file)
        if p_file.exists():
            prosedur_custom = p_file.read_text(encoding="utf-8", errors="ignore")
    req = DraftRequest(
        template_jinja_path=str(args.template),
        judul_laporan=args.title,
        nama=args.nama,
        nim=args.nim,
        kelompok=args.kelompok,
        topik_keywords=args.keywords,
        data_pengamatan=args.data,
        prosedur_custom=prosedur_custom,
        llm_provider=args.provider,
        api_key=args.api_key,
        llm_model=args.model,
        deep_read_oa=not args.fast,
        output_filename=out_path.name if out_path else "",
    )
    out_dir = out_path.parent if out_path else OUTPUTS_DIR
    res = synthesize_draft(req, outputs_dir=out_dir)

    dv = res.docx_verification
    sync = res.citation_sync
    panel_txt = (
        f"Output: {res.output_docx_path}\n"
        f"Mode: {res.mode_used}\n"
        f"Floating Boxes/Anchors/VML/Frame: {dv['txbx_count']}/{dv['anchor_count']}/{dv['vml_shape_count']}/{dv['frame_pr_count']}\n"
        f"Referensi Terverifikasi DOI: {sync['total_references']} (Tersitasi: {sync['cited_count']}, Sync: {sync['synced']})\n"
        f"Pendahuluan: {res.word_counts['pendahuluan']} kata (~{res.estimated_pages['pendahuluan']} hal)\n"
        f"Tinjauan Pustaka: {res.word_counts['tinjauan_pustaka']} kata (~{res.estimated_pages['tinjauan_pustaka']} hal)"
    )
    console.print(Panel(panel_txt, title="Ringkasan Auto-Drafting", border_style="green"))
    return 0 if dv["passed"] and sync["synced"] else 2


def _cmd_verify(args: argparse.Namespace) -> int:
    path = Path(args.docx_path)
    if not path.exists():
        console.print(f"[red]File tidak ditemukan:[/red] {path}")
        return 1
    is_tpl = path.name.endswith("_HUMAN.docx") or path.name.endswith("_JINJA.docx")
    rep = verify_pure_docx(path, is_template=is_tpl)
    tbl = Table(title=f"Audit OOXML: {path.name}")
    tbl.add_column("Pemeriksaan")
    tbl.add_column("Hasil")
    tbl.add_row("w:txbxContent", str(rep.txbx_count))
    tbl.add_row("wp:anchor", str(rep.anchor_count))
    tbl.add_row("v:shape / v:textbox", str(rep.vml_shape_count))
    tbl.add_row("w:framePr", str(rep.frame_pr_count))
    tbl.add_row("wp:inline (Gambar Inline)", str(rep.inline_image_count))
    tbl.add_row("w:tbl (Tabel Native)", str(rep.native_table_count))
    tbl.add_row("Callout Instruksi Bocor", ", ".join(rep.leaked_callouts) or "0")
    tbl.add_row("Tag Jinja Tersisa", ", ".join(rep.unrendered_jinja_tags) or "0")
    for s in rep.sections_audit:
        tbl.add_row(
            f"Section {s.index}",
            f"{s.width_cm}x{s.height_cm} cm | margin ({s.margin_left_cm}-{s.margin_top_cm}-{s.margin_right_cm}-{s.margin_bottom_cm}) | pgNum={s.page_num_fmt} | A4_4333={s.is_a4_4333}",
        )
    tbl.add_row("STATUS AKHIR", "[green]LULUS[/green]" if rep.passed else "[red]GAGAL[/red]")
    console.print(tbl)
    return 0 if rep.passed else 2


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="draftlab", description="DraftLab CLI")
    sub = parser.add_subparsers(dest="command", required=True)

    p_dec = sub.add_parser("deconstruct", help="Bongkar PDF panduan menjadi template HUMAN & JINJA")
    p_dec.add_argument("pdf_path", help="Path ke file PDF panduan")
    p_dec.add_argument("--stem", default=None, help="Nama dasar template output (opsional)")
    p_dec.add_argument("--out-dir", default=str(TEMPLATES_OUT_DIR), help="Direktori output template")

    p_harv = sub.add_parser("harvest", help="Uji pencarian referensi live OpenAlex + Crossref")
    p_harv.add_argument("query", help="Kata kunci topik ilmiah")
    p_harv.add_argument("--min-sources", type=int, default=5)
    p_harv.add_argument("--max-age", type=int, default=10)
    p_harv.add_argument("--fast", action="store_true", help="Lewati ekstrak full-text PDF OA (pakai abstrak saja)")

    p_dr = sub.add_parser("draft", help="Buat draf laporan .docx lengkap dari template JINJA")
    p_dr.add_argument("--template", required=True, help="Path ke *_JINJA.docx")
    p_dr.add_argument("--title", default="LAPORAN AKHIR PRAKTIKUM FISIKA TANAH")
    p_dr.add_argument("--keywords", required=True, help="Kata kunci riset")
    p_dr.add_argument("--nama", default="BUDI SANTOSO")
    p_dr.add_argument("--nim", default="2310512110001")
    p_dr.add_argument("--kelompok", default="KELOMPOK 1")
    p_dr.add_argument("--data", default="", help="Catatan data pengamatan")
    p_dr.add_argument("--prosedur-file", default="", help="Path file teks/markdown berisi Bahan, Alat & Prosedur Kerja kustom")
    p_dr.add_argument("--provider", default="gemini", choices=["gemini", "openai", "groq", "fallback"])
    p_dr.add_argument("--api-key", default="")
    p_dr.add_argument("--model", default="")
    p_dr.add_argument("--fast", action="store_true", help="Lewati ekstrak full-text PDF OA (mode cepat)")
    p_dr.add_argument("--out", default="", help="Path file .docx output")

    p_ver = sub.add_parser("verify", help="Audit .docx untuk 0 floating box & margin A4 4-3-3-3")
    p_ver.add_argument("docx_path", help="Path ke file .docx")

    p_srv = sub.add_parser("serve", help="Jalankan Web Studio (lokal atau publik via HOST/PORT)")
    p_srv.add_argument("--host", default=None, help="Bind host (default 127.0.0.1 lokal / 0.0.0.0 cloud)")
    p_srv.add_argument("--port", type=int, default=None, help="Bind port (default PORT env / 7860 HF / 8080 lokal)")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.command == "deconstruct":
        return _cmd_deconstruct(args)
    if args.command == "harvest":
        return _cmd_harvest(args)
    if args.command == "draft":
        return _cmd_draft(args)
    if args.command == "verify":
        return _cmd_verify(args)
    if args.command == "serve":
        run_server(host=args.host, port=args.port)
        return 0
    return 1
