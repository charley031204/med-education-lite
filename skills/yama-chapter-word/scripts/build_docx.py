"""Render a question-only YAMA Word file from the IR and a plan (yama-print/1.4.4).

The plan decides which questions appear, in which order and section. This script
only renders. It does not select, merge or reorder questions by itself. The LLM writes
the plan in the order rule of references/ARRANGEMENT_OUTPUT.md §10 (default: exam year, latest first, then
lecture page ascending). "arrangement" only tells validate which rule to check.

A new page starts before every section after the first (one section is one lecture
topic) and before an item with "page_break_before": true (a topic change inside one
section). The flag is ignored before the first question item of a section, because the
section already starts a new page. The break is outside the measured item block.

plan.json:
{
  "title": "<과목> <범위> 기출 야마",
  "subtitle": "<주제> (<교수> 교수님)",
  "meta": "<원본·생성일 한 줄>",                 (optional)
  "comment": ["<녹음정제본의 시험 관련 언급>"],   (optional; only with a transcript)
  "arrangement": "year_page",                    (optional: year_page | lecture_page | custom)
  "sections": [
    {"kind": "main", "heading": "<optional topic heading>",
     "items": [
       {"heading": "<시험 블록 헤딩, e.g. 23(2) 1차 MCQ>", "page_break_before": false},
       {"ids": ["<id>", "<merged id>"], "pages": [12, 13], "author": "<optional>",
        "context": {"label": "<optional>", "text": "<verbatim shared case text>",
                    "images": ["<optional image file of the shared case, from the IR>"]},
        "merge_note": "<optional text that replaces the automatic notice>",
        "page_break_before": false,
        "basis": "<selection evidence; not printed>"}]},
    {"kind": "other", "heading": "타교수 야마", "note": "<optional>", "items": [...]}
  ]
}

Usage:
    python build_docx.py --ir ir.json --plan plan.json --images "<image folder>" \
        --merges merges.json --out "<folder or .docx path>"
Exit code 0 means verdict OK. Any other result is CHECK.
"""
import argparse
import hashlib
import json
import re
import sys
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from docx import Document  # noqa: E402
from docx.enum.style import WD_STYLE_TYPE  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Cm, Pt, RGBColor, Twips  # noqa: E402
from docx.text.paragraph import Paragraph  # noqa: E402

from yama_ir import (FORMAT_REVISION, choice_order_differs, cover_round, display_tag,  # noqa: E402
                     history_line, index_ir, load_ir, printable_lines, sort_members)
from yama_layout import YamaLayout, iter_paragraphs  # noqa: E402
from yama_readability import display_lines, statement_blocks, stem_parts  # noqa: E402

GRAY = RGBColor(0x55, 0x55, 0x55)
RED = RGBColor(0xC0, 0x00, 0x00)
CHOICE_INDENT = Cm(0.5)
IMAGE_MAX_CM, IMAGE_MIN_CM = 15.0, 8.0
# Inline HTML kept by the rawmd. Supported tags print as Word run formatting.
INLINE_RE = re.compile(r"<(u|sup|sub|strong|b|i|em)>(.*?)</\1>", re.I | re.S)


def plain(text):
    """Printed text of a line: supported inline tags removed."""
    return INLINE_RE.sub(lambda m: m.group(2), text)


# ---------------------------------------------------------------- styles
def setup_document():
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21.0), Cm(29.7)
    for side in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
        setattr(section, side, Twips(1247))
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(10.5)
    normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "바탕")
    normal.paragraph_format.line_spacing = 1.05
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Twips(20)
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = "1"
    run.append(text)
    field.append(run)
    footer._p.append(field)
    return doc


def font(run, size=10.5, bold=False, italic=False, color=None):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "바탕")
    return run


def inline(p, text, size=10.5, bold=False, italic=False, color=None):
    """Add text to a paragraph. <u>, <sup>, <sub>, <b>/<strong>, <i>/<em> become run formatting."""
    position = 0
    for match in INLINE_RE.finditer(text):
        if match.start() > position:
            font(p.add_run(text[position:match.start()]), size, bold, italic, color)
        tag = match.group(1).lower()
        run = font(p.add_run(match.group(2)), size, bold or tag in ("b", "strong"),
                   italic or tag in ("i", "em"), color)
        run.underline = tag == "u" or None
        run.font.superscript = tag == "sup" or None
        run.font.subscript = tag == "sub" or None
        position = match.end()
    if position < len(text):
        font(p.add_run(text[position:]), size, bold, italic, color)


def paragraph(doc, text="", size=10.5, bold=False, italic=False, color=None, indent=None,
              before=None, after=None, align=None):
    p = doc.add_paragraph()
    if text:
        inline(p, text, size, bold, italic, color)
    fmt = p.paragraph_format
    if indent is not None:
        fmt.left_indent = indent
    if before is not None:
        fmt.space_before = before
    if after is not None:
        fmt.space_after = after
    if align is not None:
        p.alignment = align
    return p


def bordered_table(doc, caption=None, size="6"):
    table = doc.add_table(rows=1, cols=1)
    table.autofit = False
    section = doc.sections[-1]
    width = section.page_width - section.left_margin - section.right_margin
    table.columns[0].width = width
    table.cell(0, 0).width = width
    if caption:
        style_name = "Yama Statement Box"
        if style_name not in doc.styles:
            doc.styles.add_style(style_name, WD_STYLE_TYPE.TABLE)
        table.style = style_name
        node = OxmlElement("w:tblCaption")
        node.set(qn("w:val"), caption)
        table._tbl.tblPr.append(node)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right"):
        border = OxmlElement(f"w:{edge}")
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), size)
        border.set(qn("w:color"), "000000")
        borders.append(border)
    table._tbl.tblPr.append(borders)
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    return table


def statement_box(doc, lines):
    table = bordered_table(doc, caption="YamaStatementBox")
    for index, line in enumerate(lines):
        p = table.cell(0, 0).paragraphs[0] if index == 0 else table.cell(0, 0).add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        inline(p, line.strip(), 10.5)


def context_box(doc, box):
    table = bordered_table(doc, size="8")
    p = table.cell(0, 0).paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    if box.get("label"):
        font(p.add_run(f"{box['label']}\n"), 9, italic=True, color=GRAY)
    inline(p, box["text"], 10)


def heading(doc, text, size, before, border=False, page_break=False):
    if page_break:
        doc.add_page_break()
    p = paragraph(doc, text, size, bold=True, before=Pt(before), after=Pt(4))
    p.paragraph_format.keep_with_next = True
    if border:
        bdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        for key, value in (("val", "single"), ("sz", "6"), ("color", "999999")):
            bottom.set(qn(f"w:{key}"), value)
        bdr.append(bottom)
        p._p.get_or_add_pPr().append(bdr)
    return p


def image_paragraph(doc, root, image, missing):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    path = Path(root) / image["file"]
    if path.is_file():
        width = image.get("width_px")
        cm = IMAGE_MAX_CM if not width else max(IMAGE_MIN_CM, min(width / 96 * 2.54, IMAGE_MAX_CM))
        p.add_run().add_picture(str(path), width=Cm(cm))
    else:
        font(p.add_run(f"[이미지 누락: {image['file']}]"), 9, italic=True, color=RED)
        missing.append(image["file"])
    return p


# ---------------------------------------------------------------- items
def fmt_pages(pages):
    if not pages:
        return ""
    values = sorted({int(p) for p in pages})
    parts, start, prev = [], values[0], values[0]
    for value in values[1:] + [None]:
        if value is not None and value == prev + 1:
            prev = value
            continue
        parts.append(str(start) if start == prev else f"{start}~{prev}")
        if value is not None:
            start = prev = value
    return "p." + ", ".join(parts)


def image_signature(q, group):
    """The images of one member: SHA-256 values from merges.json when the script recorded
    them, else the IR image file names. Used to decide the image merge notice."""
    recorded = ((group or {}).get("images") or {}).get(q["id"])
    if recorded and all(image.get("sha256") for image in recorded):
        return tuple(sorted(image["sha256"] for image in recorded))
    return tuple(sorted(image["file"] for line in printable_lines(q) if line["kind"] == "image"
                        for image in line["images"]))


def merge_notice(item, members, groups):
    if item.get("merge_note"):
        return f"※ 병합 공시: {item['merge_note']}"
    if len(members) < 2:
        return None
    group = groups.get(frozenset(q["id"] for q in members))
    notes = []
    # Same rule as validate.required_notices: a member prints the paired choices in another order.
    if choice_order_differs(members):
        notes.append(f"연도별 선지 순서가 달라 최신 복기({members[0]['year']}년)의 순서로 수록함")
    # Any merged item (script group or LLM-added group) whose members carry different images.
    signatures = {image_signature(q, group) for q in members}
    if image_signature(members[0], group) and len(signatures) > 1:
        notes.append("연도별 이미지 파일은 다르나 같은 사진으로 판단해 대표 이미지 한 장만 수록함")
    return "※ 병합 공시: " + "; ".join(notes) if notes else None


def body_units(q):
    """Group printable lines into render units. Statement lines become boxes."""
    units, text_run = [], []

    def flush():
        for boxed, lines in statement_blocks(part for line in text_run for part in display_lines(line)):
            units.append(("box", lines) if boxed else ("text", lines[0]))
        text_run.clear()

    for line in printable_lines(q):
        kind = line["kind"]
        if kind == "text" and not line.get("bold"):
            text_run.append(line["text"])
            continue
        flush()
        if kind == "image":
            units.append(("image", line))
        elif kind == "choice":
            units.extend(("choice", part) for part in display_lines(line["text"]))
        elif kind in ("subq", "heading") or line.get("bold"):
            units.append(("strong", line["text"]))
        elif kind == "note":
            units.append(("note", f"[{line['text']}]"))
        else:
            units.append(("text", line.get("text", "")))
    flush()
    return units


def stem_line(item, members):
    lead, boxes = stem_parts(display_lines(members[0]["stem"]))
    text = display_tag(members) + " " + "\n".join(lead)
    suffix = ""
    if item.get("pages"):
        suffix += f"  ({fmt_pages(item['pages'])})"
    if item.get("author"):
        suffix += f"  (출제: {item['author']})"
    return text, suffix, boxes


def expected_lines(item, members, groups):
    """Independent expected printed text, built from the IR (not from Word)."""
    lines = []
    if item.get("context"):
        box = item["context"]
        lines.append((f"{box['label']}\n" if box.get("label") else "") + box["text"])
    text, suffix, boxes = stem_line(item, members)
    lines.extend([text + suffix, history_line(members)])
    lines.extend(line for _, block in boxes for line in block)
    for kind, value in body_units(members[0]):
        if kind == "box":
            lines.extend(value)
        elif kind == "image":
            if value.get("text"):
                lines.append(value["text"])
        elif value.strip():
            lines.append(value.strip())
    notice = merge_notice(item, members, groups)
    if notice:
        lines.append(notice)
    return [plain(line) for line in lines]


def render_item(doc, item, members, groups, image_root, missing):
    if item.get("context"):
        context_box(doc, item["context"])
    text, suffix, boxes = stem_line(item, members)
    stem = paragraph(doc, before=Pt(4 if item.get("context") else 10), after=Pt(3))
    inline(stem, text, 10.5, bold=True)
    if suffix:
        font(stem.add_run(suffix), 9, color=GRAY)
    paragraph(doc, history_line(members), 9, color=GRAY)
    for _, block in boxes:
        statement_box(doc, block)
    # Keep the case box bound to a root-level stem and its history. Its
    # figures lead the question body, followed by the question-specific ones.
    for name in item.get("context", {}).get("images", []):
        image_paragraph(doc, image_root, {"file": name, "width_px": None}, missing)
    for kind, value in body_units(members[0]):
        if kind == "box":
            statement_box(doc, value)
        elif kind == "image":
            if value.get("text"):
                paragraph(doc, value["text"])
            for image in value["images"]:
                image_paragraph(doc, image_root, image, missing)
        elif kind == "choice":
            paragraph(doc, value.strip(), indent=CHOICE_INDENT)
        elif kind == "strong":
            paragraph(doc, value.strip(), bold=True, before=Pt(4))
        elif kind == "note":
            paragraph(doc, value, 9, italic=True, color=GRAY)
        elif value.strip():
            paragraph(doc, value.strip())
    notice = merge_notice(item, members, groups)
    if notice:
        paragraph(doc, notice, 9, italic=True, color=GRAY)


BREAK_RE = re.compile(r"<br\s*/?\s*>", re.I)


def squash(text):
    """Characters that must survive printing: no whitespace, no brackets, no <br>."""
    return re.sub(r"[\s\[\]]", "", BREAK_RE.sub("", text))


def source_preserved(item, members, groups, printed):
    """Independent of display_lines/stem_parts: every non-whitespace source character of the
    representative (stem and printable lines) appears in the printed item, in order."""
    q = members[0]
    source = plain(q["stem"] + "".join(line.get("text", "") for line in printable_lines(q)))
    lines = list(printed)
    if item.get("context") and lines:
        lines.pop(0)
    if not lines:
        return False
    text, suffix, _ = stem_line(item, members)
    first = lines.pop(0)
    tag = display_tag(members) + " "
    if not first.startswith(tag) or (suffix and not first.endswith(suffix)):
        return False
    first = first[len(tag):len(first) - len(suffix) if suffix else None]
    if lines and lines[0] == history_line(members):
        lines.pop(0)
    if merge_notice(item, members, groups) and lines:
        lines.pop()
    return squash(first + "".join(lines)) == squash(source)


def document_lines(doc, elements):
    return [p.text for root in elements for node in root.iter(qn("w:p"))
            for p in [Paragraph(node, doc)] if p.text]


# ---------------------------------------------------------------- build
TITLE_RE = re.compile(r"^(?P<subject>.+?)\s+(?P<scope>\S+)\s+기출\s+야마$")


def plan_rounds(plan, by_id):
    """The exam rounds ('1차', '2차', '추가시험') of the plan's questions (yama_ir.cover_round).
    Type values such as 'MEQ2' and empty rounds are skipped."""
    return sorted({cover_round(by_id[qid].get("round_raw")) for section in plan["sections"]
                   for item in section["items"] for qid in item.get("ids", []) if qid in by_id} - {""})


def cover_title(plan, by_id):
    """Return (printed title, record). Questions of two or more rounds print the scope '합본'
    (WORD_FORMAT §2). The record goes to the report when the title changed, else None."""
    title = plan["title"]
    rounds = plan_rounds(plan, by_id)
    match = TITLE_RE.match(title.strip())
    if len(rounds) > 1 and match and match.group("scope") != "합본":
        printed = f"{match.group('subject')} 합본 기출 야마"
        return printed, {"plan_title": title, "printed_title": printed, "rounds": rounds}
    return title, None


def build(args):
    ir = load_ir(args.ir)
    by_id = index_ir(ir)
    plan = json.loads(Path(args.plan).read_text(encoding="utf-8"))
    merges = json.loads(Path(args.merges).read_text(encoding="utf-8")) if args.merges else {"groups": []}
    groups = {frozenset(g["members"]): g for g in merges["groups"]}
    errors = []
    title, cover_scope = cover_title(plan, by_id)
    doc = setup_document()
    paragraph(doc, title, 16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    paragraph(doc, plan["subtitle"], 13, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    sources = [Path(source["rawmd"]).stem for source in ir.get("sources") or [] if source.get("rawmd")]
    meta = plan.get("meta") or ("원본: " + ", ".join(sources) + " · " if sources else "") \
        + f"생성일: {date.today().isoformat()}"
    paragraph(doc, meta, 9, color=GRAY, align=WD_ALIGN_PARAGRAPH.CENTER)
    if plan.get("comment"):
        heading(doc, "[정리자 comment]", 11, 12)
        for line in plan["comment"]:
            paragraph(doc, f"- {line}", 10, indent=Cm(0.4), after=Pt(2))
    layout = YamaLayout(doc, source_dirs=[args.images], parallel_images=True)
    checks, missing, seen, pool = [], [], {}, None
    for section_index, section in enumerate(plan["sections"]):
        other = section.get("kind") == "other"
        # Every section after the first starts a new page: one section is one lecture topic,
        # and the other-professor section starts on a new page (WORD_FORMAT §2).
        if section.get("heading"):
            heading(doc, section["heading"], 14 if other else 13, 18, border=not other,
                    page_break=section_index > 0)
        else:
            if section_index > 0:
                doc.add_page_break()
            if other:
                errors.append("other-professor section needs a heading")
        if section.get("note"):
            paragraph(doc, section["note"], 9, italic=True, color=GRAY).paragraph_format.keep_with_next = True
        rendered = 0  # question items of this section; "page_break_before" before the first is ignored
        for item in section["items"]:
            if "heading" in item and "ids" not in item:
                heading(doc, item["heading"], 12, 13, page_break=bool(item.get("page_break_before")) and rendered > 0)
                continue
            if item.get("page_break_before") and rendered > 0:
                doc.add_page_break()  # before `start`: the break stays outside the measured block
            rendered += 1
            unknown = [qid for qid in item["ids"] if qid not in by_id]
            if unknown:
                errors.append(f"unknown ids: {unknown}")
                continue
            for qid in item["ids"]:
                if qid in seen:
                    errors.append(f"{qid} appears twice")
                seen[qid] = section.get("kind", "main")
            members = sort_members([by_id[qid] for qid in item["ids"]])
            if len(members) > 1:
                group = next((g for g in merges["groups"] if set(item["ids"]) <= set(g["members"])), None)
                if group is None or group.get("decision") != "merge":
                    errors.append(f"merge not approved in merges.json: {item['ids']}")
            if item.get("context"):
                if pool is None:
                    pool = "\n".join([q["stem"] for q in ir["questions"]]
                                     + [line.get("text", "") for q in ir["questions"] for line in q["lines"]])
                if item["context"]["text"] not in pool:
                    errors.append(f"context text is not verbatim IR text: {item['ids'][0]}")
                known = {image["file"] for q in ir["questions"] for line in q["lines"]
                         if line["kind"] == "image" for image in line["images"]}
                for name in item["context"].get("images", []):
                    if name not in known:
                        errors.append(f"context image is not an IR image: {name}")
            start = len(doc.element.body)
            expected = expected_lines(item, members, groups)
            render_item(doc, item, members, groups, args.images, missing)
            elements = list(doc.element.body)[start - 1:-1]
            key = " · ".join(q["id"] for q in members)
            printed = document_lines(doc, elements)
            checks.append({"ids": [q["id"] for q in members], "text_ok": expected == printed,
                           "display_content_preserved": source_preserved(item, members, groups, printed)})
            layout.add_block(start, f"{len(checks)}:{key}")
    out = Path(args.out)
    if out.suffix.lower() != ".docx":
        safe = re.sub(r'[\\/:*?"<>|]+', "_", plan.get("filename") or plan["subtitle"])[:80]
        out = out / f"{safe}.docx"
    layout_report = layout.save(out)
    layout_report["format_revision"] = FORMAT_REVISION
    out.with_suffix(".layout-qc.json").write_text(json.dumps(layout_report, ensure_ascii=False, indent=2),
                                                  encoding="utf-8")
    saved = Document(str(out))
    history_count = sum(p.text.startswith("※ 출제 이력: ") for p in iter_paragraphs(saved))
    report = {
        "format_revision": FORMAT_REVISION, "output": str(out),
        "document_sha256": hashlib.sha256(out.read_bytes()).hexdigest(),
        "items": len(checks), "questions": len(seen),
        "main_questions": sum(v != "other" for v in seen.values()),
        "other_questions": sum(v == "other" for v in seen.values()),
        "history_lines": history_count, "missing_images": missing, "errors": errors,
        "cover_scope_changed": cover_scope,
        "source_content_ok": all(c["text_ok"] and c["display_content_preserved"] for c in checks)
                             and history_count == len(checks),
        "source_checks": checks, "layout": layout_report,
    }
    report["verdict"] = "OK" if (report["source_content_ok"] and not errors and not missing
                                 and layout_report.get("verdict") == "OK") else "CHECK"
    out.with_suffix(".report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    brief = {k: v for k, v in report.items() if k not in ("source_checks", "layout")}
    brief["layout_verdict"] = layout_report.get("verdict")
    brief["layout_issues"] = layout_report.get("issues")
    brief["spans_pages"] = layout_report.get("word", {}).get("spans_pages")
    print(json.dumps(brief, ensure_ascii=False, indent=2))
    return report


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")  # Korean JSON on cp949 consoles
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--ir", required=True)
    parser.add_argument("--plan", required=True)
    parser.add_argument("--images", required=True)
    parser.add_argument("--merges")
    parser.add_argument("--out", required=True)
    report = build(parser.parse_args())
    raise SystemExit(0 if report["verdict"] == "OK" else 1)


if __name__ == "__main__":
    main()
