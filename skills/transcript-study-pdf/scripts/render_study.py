"""Lightweight study HTML -> A4 RIDIBatang PDF -> editable DOCX renderer and PDF merger."""

from __future__ import annotations

import argparse
import base64
import hashlib
from html import escape
import json
import mimetypes
from pathlib import Path
import re
import shutil
import sys

SKILL = Path(__file__).resolve().parents[1]
ASSETS = SKILL / "assets"
COLORS = ("#285e70", "#285e70", "#327c73", "#327c73", "#786044", "#586895", "#456575")
IMG_SRC_RE = re.compile(r'(<img\b[^>]*?\bsrc\s*=\s*)(["\'])([^"\']+)\2', re.I)


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def embed_images(fragment: str, base_dir: Path, embedded: list[dict]) -> str:
    def replace(match: re.Match[str]) -> str:
        prefix, quote, src = match.groups()
        if src.startswith("data:image/"):
            return match.group(0)
        if re.match(r"^(https?|file):", src, re.I):
            raise ValueError(f"Remote image URL is not allowed: {src}")
        img_path = Path(src)
        if not img_path.is_absolute():
            img_path = base_dir / img_path
        img_path = img_path.resolve(strict=True)
        mime = mimetypes.guess_type(img_path.name)[0] or "image/png"
        if not mime.startswith("image/"):
            raise ValueError(f"Not an image file: {img_path}")
        raw = img_path.read_bytes()
        embedded.append({"path": str(img_path), "sha256": hashlib.sha256(raw).hexdigest()})
        b64 = base64.b64encode(raw).decode("ascii")
        return f"{prefix}{quote}data:{mime};base64,{b64}{quote}"

    return IMG_SRC_RE.sub(replace, fragment)


def build_html(data: dict, base_dir: Path) -> tuple[str, list[dict]]:
    if not isinstance(data.get("title"), str) or not data["title"].strip():
        raise ValueError("title is required")
    sections = data.get("sections")
    if not isinstance(sections, list) or not sections:
        raise ValueError("sections must be a non-empty list")

    font_b64 = base64.b64encode((ASSETS / "RIDIBatang-9.otf").read_bytes()).decode("ascii")
    css = (ASSETS / "study.css").read_text(encoding="utf-8")
    extra_css = data.get("extra_css", "")
    paginate_js = (SKILL / "scripts/paginate_study.js").read_text(encoding="utf-8")

    title = escape(data["title"].strip())
    meta_parts = [escape(data[k].strip()) for k in ("professor", "date") if isinstance(data.get(k), str) and data[k].strip()]
    metadata = " · ".join(meta_parts)

    templates: list[str] = []
    embedded: list[dict] = []
    for idx, sec in enumerate(sections):
        if not isinstance(sec.get("title"), str) or not sec["title"].strip():
            raise ValueError(f"sections[{idx}].title is required")
        if not isinstance(sec.get("html"), str) or not sec["html"].strip():
            raise ValueError(f"sections[{idx}].html is required")
        chapter = sec.get("chapter", idx)
        ch_num = int(chapter) if str(chapter).isdigit() else idx
        accent = COLORS[max(ch_num - 1, 0) % len(COLORS)]
        heading = escape(sec["title"].strip())
        subtitle = f"<p>{escape(sec['subtitle'].strip())}</p>" if isinstance(sec.get("subtitle"), str) and sec["subtitle"].strip() else ""
        cover = f'<div class="cover">{metadata}<b>{title}</b></div>' if idx == 0 else ""
        compact = " compact" if sec.get("compact") else ""
        body_html = embed_images(sec["html"], base_dir, embedded)
        templates.append(
            f'<template data-chapter="{ch_num}">'
            f'<section class="sheet{compact}" data-chapter="{ch_num}" style="--accent:{accent}">'
            f'<div class="running"><span>{title}</span><span>{metadata}</span></div>'
            f'{cover}'
            f'<div class="pagehead"><span class="num">{ch_num:02d}</span><div><h2>{heading}</h2>{subtitle}</div></div>'
            f'<div class="content">{body_html}</div>'
            f'<div class="footer"><span>{heading}</span><span class="page-number"></span></div>'
            f'</section></template>'
        )

    font_face = (
        f'@font-face{{font-family:Ridi;src:url(data:font/otf;base64,{font_b64}) format("opentype");'
        f'font-weight:400;font-style:normal;font-display:block}}'
    )
    markup = (
        f'<!doctype html><html lang="ko"><head><meta charset="utf-8"><title>{title}</title>'
        f'<style>{font_face}\n{css}\n{extra_css}</style></head>'
        f'<body>{"".join(templates)}<main id="pages"></main>'
        f'<script>{paginate_js}</script></body></html>'
    )
    return markup, embedded


def render_pdf(html_path: Path, pdf_path: Path) -> dict:
    from playwright.sync_api import sync_playwright

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        try:
            page = browser.new_page(viewport={"width": 1000, "height": 1200})
            page.emulate_media(media="print")
            page.route("**/*", lambda r: r.abort() if r.request.url.startswith(("http:", "https:")) else r.continue_())
            page.goto(html_path.resolve().as_uri(), wait_until="load")
            page.evaluate('document.fonts.load("10.6pt Ridi")')
            page.evaluate("document.fonts.ready")
            page.evaluate("""Promise.all(Array.from(document.querySelectorAll('template')).flatMap(t =>
                Array.from(t.content.querySelectorAll('img'))).map(async img => {
                const probe = new Image(); probe.src = img.src; await probe.decode();
                img.width = probe.naturalWidth; img.height = probe.naturalHeight;
            }))""")
            layout = page.evaluate("window.paginateStudy()")
            page.pdf(path=str(pdf_path), format="A4", print_background=True,
                     prefer_css_page_size=True, display_header_footer=False)
        finally:
            browser.close()
    if not pdf_path.exists() or pdf_path.stat().st_size < 100:
        raise RuntimeError("Chromium did not produce a valid PDF.")
    return layout


def render_page_pngs(pdf_path: Path, work_dir: Path, prefix: str = "page") -> int:
    import fitz

    with fitz.open(pdf_path) as doc:
        for i, page in enumerate(doc, 1):
            page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5)).save(work_dir / f"{prefix}-{i:03d}.png")
        return len(doc)


def convert_pdf_to_docx(pdf_path: Path, docx_path: Path) -> None:
    from pdf2docx import Converter

    cv = Converter(str(pdf_path))
    try:
        cv.convert(str(docx_path))
    finally:
        cv.close()
    if not docx_path.exists() or docx_path.stat().st_size < 100:
        raise RuntimeError("pdf2docx did not produce a valid DOCX.")


def cmd_render(args: argparse.Namespace) -> int:
    input_path = args.input.resolve()
    out_base = args.output.resolve()
    pdf_out = out_base.with_suffix(".pdf")
    docx_out = out_base.with_suffix(".docx")
    work_dir = args.work_dir.resolve()

    if not args.overwrite and (pdf_out.exists() or docx_out.exists()):
        raise ValueError("Output exists; pass --overwrite to replace.")

    data = json.loads(input_path.read_text(encoding="utf-8-sig"))
    originals = {(input_path.parent / p).resolve() for p in data.get("originals", [])}
    originals.add(input_path)
    if pdf_out in originals or docx_out in originals:
        raise ValueError("Output path overlaps an input or original source file.")

    work_dir.mkdir(parents=True, exist_ok=True)
    pdf_out.parent.mkdir(parents=True, exist_ok=True)

    markup, embedded = build_html(data, input_path.parent)
    html_work = work_dir / "study.html"
    pdf_work = work_dir / "study.pdf"
    docx_work = work_dir / "study.docx"
    html_work.write_text(markup, encoding="utf-8")

    layout = render_pdf(html_work, pdf_work)
    pages = render_page_pngs(pdf_work, work_dir, prefix="page")
    shutil.copyfile(pdf_work, pdf_out)

    docx_status = "skipped"
    if not args.pdf_only:
        convert_pdf_to_docx(pdf_work, docx_work)
        shutil.copyfile(docx_work, docx_out)
        docx_status = "created"

    report = {
        "status": "ok",
        "pdf": str(pdf_out),
        "pdf_sha256": sha256(pdf_out),
        "docx": str(docx_out) if docx_status == "created" else None,
        "docx_sha256": sha256(docx_out) if docx_status == "created" else None,
        "pages": pages,
        "embedded_images": len(embedded),
        "warnings": layout.get("warnings", []),
        "page_png_dir": str(work_dir),
    }
    (work_dir / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False))
    return 0


def cmd_merge(args: argparse.Namespace) -> int:
    import fitz

    out_path = args.out.resolve()
    if out_path.exists() and not args.overwrite:
        raise ValueError("Merged PDF exists; pass --overwrite to replace.")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    merged = fitz.open()
    toc = []
    try:
        for idx, item in enumerate(args.inputs):
            if "=" in item and not Path(item).exists():
                label, raw_path = item.split("=", 1)
            else:
                raw_path = item
                label = Path(raw_path).stem
            src_path = Path(raw_path).resolve(strict=True)
            if src_path == out_path:
                raise ValueError("Merged output overlaps an input PDF.")
            start_page = len(merged) + 1
            with fitz.open(src_path) as part:
                merged.insert_pdf(part)
            toc.append([1, label.strip() or f"Lecture {idx + 1}", start_page])
        merged.set_toc(toc)
        merged.save(out_path)
        total = len(merged)
    finally:
        merged.close()
    print(json.dumps({"status": "ok", "output": str(out_path), "pages": total, "bookmarks": toc}, ensure_ascii=False))
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_render = sub.add_parser("render", help="Render study JSON (with HTML sections) to PDF and DOCX")
    p_render.add_argument("input", type=Path)
    p_render.add_argument("--output", type=Path, required=True, help="Output path without extension")
    p_render.add_argument("--work-dir", type=Path, required=True)
    p_render.add_argument("--pdf-only", action="store_true")
    p_render.add_argument("--overwrite", action="store_true")

    p_merge = sub.add_parser("merge", help="Merge same-YAMA lecture PDFs with bookmarks")
    p_merge.add_argument("--out", type=Path, required=True)
    p_merge.add_argument("--overwrite", action="store_true")
    p_merge.add_argument("inputs", nargs="+", help="PDF paths or 'Title=path.pdf'")

    args = parser.parse_args(argv)
    try:
        return cmd_render(args) if args.cmd == "render" else cmd_merge(args)
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
