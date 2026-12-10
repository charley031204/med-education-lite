"""Check a question against its source PDF. Use it only for questions whose text
is unclear or cannot be recovered from the rawmd.

Ask the user for the PDF path each time. Do not store the path in the skill.
Extract text first. Render a page image only when the text is not enough.

The CSV `page` is a page inside the PDF of the row's `source`. Read it as a
(`source`, `page`) pair. With one source, it is the combined PDF page. With several
sources, give --pdf the PDF of that question's source (ask the user which file).
    python pdf_probe.py text --ir ir.json --id <id> --pdf "<PDF of that source>" [--around 1]
If the PDF at hand does not match the source split, do not use `page`. Search the
stem text in every PDF of a folder instead.
    python pdf_probe.py find --ir ir.json --id <id> --dir "<split folder>" [--chars 40]
    python pdf_probe.py find --query "<text>" --dir "<split folder>"
Page image (writes a PNG into --out-dir, for example a scratch folder):
    python pdf_probe.py render --pdf "<file.pdf>" --page 12 --out-dir "<scratch>" [--dpi 150]

Pages are 1-based. Corrections to source text need user approval and go into an
ingest overrides file or the rawmd owner's process, not into this script's output.
"""
import argparse
import json
import re
import sys
import unicodedata
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from yama_ir import index_ir, load_ir  # noqa: E402

try:
    import fitz  # PyMuPDF
except ImportError:  # pragma: no cover - depends on the host
    fitz = None


def squash(text):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text or ""))


def page_text(path, page):
    if fitz is not None:
        with fitz.open(path) as document:
            return document[page - 1].get_text()
    from pypdf import PdfReader
    return PdfReader(str(path)).pages[page - 1].extract_text() or ""


def page_count(path):
    if fitz is not None:
        with fitz.open(path) as document:
            return document.page_count
    from pypdf import PdfReader
    return len(PdfReader(str(path)).pages)


def question(args):
    q = index_ir(load_ir(args.ir)).get(args.id)
    if q is None:
        raise SystemExit(f"unknown id: {args.id}")
    return q


def cmd_text(args):
    ir = load_ir(args.ir)
    q = index_ir(ir).get(args.id)
    if q is None:
        raise SystemExit(f"unknown id: {args.id}")
    sources = sorted({item.get("source", "") for item in ir["questions"]})
    page = int(q["page"])
    total = page_count(args.pdf)
    pages = [p for p in range(page - args.around, page + args.around + 1) if 1 <= p <= total]
    stem = squash(q["stem"])[:args.chars]
    result = []
    for number in pages:
        text = page_text(args.pdf, number)
        result.append({"page": number, "stem_found": bool(stem) and stem in squash(text), "text": text})
    report = {"id": q["id"], "source": q.get("source", ""), "csv_page": page, "pages": result}
    if len(sources) > 1:
        report["note"] = (f"IR has {len(sources)} sources. csv_page is a page of source "
                          f"{q.get('source', '')} only. --pdf must be that source's PDF.")
    print(json.dumps(report, ensure_ascii=False, indent=1))


def cmd_find(args):
    query = squash(args.query if args.query else question(args)["stem"])[:args.chars]
    if not query:
        raise SystemExit("empty query")
    hits = []
    for path in sorted(Path(args.dir).rglob("*.pdf")):
        for number in range(1, page_count(path) + 1):
            if query in squash(page_text(path, number)):
                hits.append({"pdf": path.name, "page": number})
    print(json.dumps({"query": query, "hits": hits}, ensure_ascii=False, indent=1))


def cmd_render(args):
    if fitz is None:
        raise SystemExit("PyMuPDF (fitz) is required for render")
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    with fitz.open(args.pdf) as document:
        pixmap = document[args.page - 1].get_pixmap(dpi=args.dpi)
        target = out_dir / f"{Path(args.pdf).stem}_p{args.page:04d}.png"
        pixmap.save(str(target))
    print(str(target))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")  # Korean JSON on cp949 consoles
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    sub = parser.add_subparsers(dest="command", required=True)
    text = sub.add_parser("text")
    text.add_argument("--ir", required=True)
    text.add_argument("--id", required=True)
    text.add_argument("--pdf", required=True)
    text.add_argument("--around", type=int, default=0)
    text.add_argument("--chars", type=int, default=40)
    find = sub.add_parser("find")
    find.add_argument("--ir")
    find.add_argument("--id")
    find.add_argument("--query")
    find.add_argument("--dir", required=True)
    find.add_argument("--chars", type=int, default=40)
    render = sub.add_parser("render")
    render.add_argument("--pdf", required=True)
    render.add_argument("--page", type=int, required=True)
    render.add_argument("--out-dir", required=True)
    render.add_argument("--dpi", type=int, default=150)
    args = parser.parse_args()
    {"text": cmd_text, "find": cmd_find, "render": cmd_render}[args.command](args)


if __name__ == "__main__":
    main()
