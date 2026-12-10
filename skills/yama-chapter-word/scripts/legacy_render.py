"""Legacy yama-print/1.0.7 question renderer (moved from the deleted build_yama_docx.py).

Only the shared-photo path uses it: yama_photo_word.py audits and rebuilds Word files that
older releases made with an embedded shared-photo manifest (yama-word-obsidian reads them).
New documents are built by build_docx.py (yama-print/1.4.4). Do not use this module for them.
"""
import argparse
import hashlib
import json
import re
import sys
import unicodedata
from copy import deepcopy
from types import SimpleNamespace
from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor
from docx.text.paragraph import Paragraph

from yama_layout import YamaLayout
from yama_readability import display_lines, display_text_preserved, statement_blocks, stem_parts, year_statement_blocks

# 다른 학교 기출은 연도 네임스페이스를 분리한다(이전 규격 입력의 학교 접두어 태그).
# -1000 오프셋: 내림차순 정렬 시 본교 연도(25..14) 뒤에 다른 학교 연도(23..16)가 붙는다.
KY_OFFSET = -1000


def ytag(y):
    """연도 표시. 0 = 원본에 연도 표기가 없는 문항(연도미상). 음수 = 다른 학교 기출(이전 규격의 접두어 태그)."""
    if y == 0:
        return "연도미상"
    if y < 0:
        return f"건양대{y - KY_OFFSET:02d}"
    return f"{y:02d}"
IMG_RE = re.compile(r"!\[\[([^\]|]+?)(?:\|(\d+))?\]\]")
NOTE_RE = re.compile(r"^\*\[(.+)\]\*$")

GRAY = RGBColor(0x88, 0x88, 0x88)
RED = RGBColor(0xC0, 0x00, 0x00)
BLUE = RGBColor(0x0B, 0x50, 0xC0)  # 정답 표시용

CIRCLED = {c: str(i + 1) for i, c in enumerate("①②③④⑤⑥⑦⑧⑨")}
MARKER_RE = re.compile(r"^\s*(?:\(?([가나다라마바사ㄱㄴㄷㄹㅁㅂㅅ])[).]|([①②③④⑤⑥⑦⑧⑨])|\(?(\d{1,2})\))")


def choice_marker(line):
    """선지 줄의 마커를 정규형으로: '가'/'나'/... 또는 '1'/'2'/... 없으면 None."""
    m = MARKER_RE.match(line)
    if not m:
        return None
    if m.group(1):
        return m.group(1)
    if m.group(2):
        return CIRCLED[m.group(2)]
    return str(int(m.group(3)))


def norm_correct(tok):
    tok = str(tok).strip().strip("()）.")
    return CIRCLED.get(tok, tok)


def resolve_image(rawmd_dir, reference):
    """명시 상대경로 우선, Obsidian의 형제 이미지 폴더 파일명 참조도 지원."""
    root = Path(rawmd_dir)
    candidates = [root / reference, root / "동봉 이미지" / reference,
                  root / "동봉 이미지" / Path(reference).name]
    return next((path for path in candidates if path.is_file()), candidates[0])


# ---------------------------------------------------------------- docx helpers
def set_run_font(run, size=10.5, bold=False, italic=False, color=None):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), "바탕")


def keep_block(paragraphs):
    """문항 블록이 페이지 경계에서 갈라지지 않도록 keep 속성 부여."""
    for p in paragraphs:
        p.paragraph_format.keep_together = True
    for p in paragraphs[:-1]:
        p.paragraph_format.keep_with_next = True


def render_context_box(doc, box):
    """세트형 문항의 공통지문 박스.

    페이지순 배열은 한 증례를 공유하는 세트를 정의상 흩어놓는다. 그러면 '상기 질환은?'
    같은 조응형 문두가 지문 없이 남거나(고아), 더 나쁘게는 다른 연도의 증례 뒤에 붙어
    조용히 잘못된 환자에 연결된다. 문항마다 지문을 복제해 자립시킨다.
    """
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(12)
    sp.paragraph_format.space_after = Pt(0)
    sp.paragraph_format.keep_with_next = True
    set_run_font(sp.add_run(""), 2)

    tbl = doc.add_table(rows=1, cols=1)
    tblPr = tbl._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "8")
        e.set(qn("w:color"), "000000")
        borders.append(e)
    tblPr.append(borders)
    tbl.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))

    cp = tbl.cell(0, 0).paragraphs[0]
    cp.paragraph_format.space_after = Pt(0)
    cp.paragraph_format.keep_together = True
    cp.paragraph_format.keep_with_next = True
    if box.get("label"):
        set_run_font(cp.add_run(f"{box['label']}\n"), 9, italic=True, color=GRAY)
    set_run_font(cp.add_run(box["text"]), 10)


def render_statement_box(doc, lines, correct, year=None):
    """문항 내부의 가/나/다 보기. 공통지문과 구별되는 한 셀 표."""
    style_name = "Yama Statement Box"
    if style_name not in doc.styles:
        doc.styles.add_style(style_name, WD_STYLE_TYPE.TABLE)
    table = doc.add_table(rows=1, cols=1)
    table.style = style_name
    table.autofit = False
    section = doc.sections[-1]
    width = section.page_width - section.left_margin - section.right_margin
    table.columns[0].width = width
    table.cell(0, 0).width = width
    caption = OxmlElement("w:tblCaption")
    caption.set(qn("w:val"), "YamaStatementBox")
    table._tbl.tblPr.append(caption)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right"):
        border = OxmlElement(f"w:{edge}")
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), "6")
        border.set(qn("w:color"), "000000")
        borders.append(border)
    table._tbl.tblPr.append(borders)
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    paragraphs = []
    for index, line in enumerate(lines):
        p = table.cell(0, 0).paragraphs[0] if index == 0 else table.cell(0, 0).add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        if year is not None:
            set_run_font(p.add_run(f"[{ytag(year)}] "), 9, color=GRAY)
        is_correct = choice_marker(line) in correct
        set_run_font(p.add_run(line.strip()), 10.5, bold=is_correct,
                     color=BLUE if is_correct else None)
        paragraphs.append(p)
    return paragraphs


def add_page_number(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    p._p.append(fld)


def px_to_cm(px):
    return px / 96.0 * 2.54


def add_image(doc, path, width_px, report_missing):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if path.exists():
        width_cm = max(8.0, min(px_to_cm(width_px) if width_px else 15.0, 15.0))
        p.add_run().add_picture(str(path), width=Cm(width_cm))
    else:
        run = p.add_run(f"[이미지 누락: {path.name}]")
        set_run_font(run, 9, italic=True, color=RED)
        report_missing.append(str(path))
    return p


# ---------------------------------------------------------------- rendering
def source_history(q):
    if q.get("_source_history"):
        return q["_source_history"]
    parts = []
    for member in q["nos"]:
        year, no = member.split("-", 1)
        parts.append(f"{year}{'' if year == '연도미상' else '년'} {no}번")
    return "※ 출제 이력: " + " · ".join(parts)


def fmt_pages(pages):
    """[3,4,5,9] → 'p.3~5, 9' — 연속 구간은 묶어서 읽기 쉽게."""
    if not pages:
        return "p.미상"
    ps = sorted(set(pages))
    parts, start, prev = [], ps[0], ps[0]
    for x in ps[1:] + [None]:
        if x == prev + 1:
            prev = x
            continue
        parts.append(str(start) if start == prev else f"{start}~{prev}")
        if x is not None:
            start = prev = x
    return "p." + ", ".join(parts)


def render_question(doc, q, rawmd_dir, missing_images, author_label=False, page_mode=False):
    paras = []
    box = q.get("_context_box")
    if box:
        render_context_box(doc, box)
    tag = "[" + ",".join(ytag(y) for y in q["years"]) + "]"
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4 if box else 14)
    p.paragraph_format.space_after = Pt(4)
    ans = q.get("_answer") or {}
    correct = {norm_correct(c) for c in ans.get("correct", [])}
    lead, stem_blocks = stem_parts(display_lines(q["stem"]))
    for index, line in enumerate(lead or [""]):
        prefix = f"{tag} " if index == 0 else "\n"
        color = BLUE if choice_marker(line) in correct else None
        set_run_font(p.add_run(prefix + line), 10.5, bold=True, color=color)
    if page_mode:
        set_run_font(p.add_run(f"  ({fmt_pages(q.get('_pages'))})"), 9, color=GRAY)
    if author_label and q.get("authors"):
        set_run_font(p.add_run(f"  (출제: {', '.join(q['authors'])})"), 9, italic=True, color=GRAY)
    paras.append(p)

    history = doc.add_paragraph()
    history.paragraph_format.left_indent = Cm(0.4)
    history.paragraph_format.space_after = Pt(1)
    set_run_font(history.add_run(source_history(q)), 9, color=GRAY)
    paras.append(history)

    body_blocks = statement_blocks(part for source in q["body"] for part in display_lines(source))
    prev_blank = False
    for boxed, lines in [*stem_blocks, *body_blocks]:
        if boxed:
            paras.extend(render_statement_box(doc, lines, correct))
            prev_blank = False
            continue
        line = lines[0]
        if not line.strip():
            prev_blank = True
            continue
        im = IMG_RE.search(line)
        if im:
            remainder = IMG_RE.sub("", line).strip()
            if remainder:
                bp = doc.add_paragraph()
                set_run_font(bp.add_run(remainder), 10.5)
                paras.append(bp)
            for match in IMG_RE.finditer(line):
                rel, width = match.group(1), match.group(2)
                paras.append(add_image(doc, resolve_image(rawmd_dir, rel), int(width) if width else None, missing_images))
            prev_blank = False
            continue
        bp = doc.add_paragraph()
        bp.paragraph_format.left_indent = Cm(0.4)
        bp.paragraph_format.space_before = Pt(6 if prev_blank else 0)
        bp.paragraph_format.space_after = Pt(1)
        nm = NOTE_RE.match(line.strip())
        if nm:
            set_run_font(bp.add_run(f"[{nm.group(1)}]"), 9, italic=True, color=GRAY)
        elif correct and choice_marker(line.strip()) in correct:
            set_run_font(bp.add_run(line.strip()), 10.5, bold=True, color=BLUE)
        else:
            set_run_font(bp.add_run(line.strip()), 10.5)
        paras.append(bp)
        prev_blank = False

    # 선지 통합: 대표 복기에 없는 타 연도 선지 덧붙임
    if q.get("extra_choices"):
        np_ = doc.add_paragraph()
        np_.paragraph_format.left_indent = Cm(0.4)
        np_.paragraph_format.space_before = Pt(4)
        np_.paragraph_format.space_after = Pt(1)
        set_run_font(
            np_.add_run("※ 선지 통합 — 아래는 다른 연도 복기에서만 등장한 선지"),
            9, italic=True, color=GRAY,
        )
        paras.append(np_)
        for yr, boxed, lines in year_statement_blocks(
                (yr, part) for yr, source in q["extra_choices"] for part in display_lines(source)):
            if boxed:
                paras.extend(render_statement_box(doc, lines, correct, year=yr))
                continue
            line = lines[0]
            im = IMG_RE.search(line)
            if im:
                cap = doc.add_paragraph()
                cap.paragraph_format.left_indent = Cm(0.8)
                set_run_font(cap.add_run(f"[{ytag(yr)}년 복기 이미지]"), 9, italic=True, color=GRAY)
                paras.append(cap)
                paras.append(
                    add_image(doc, resolve_image(rawmd_dir, im.group(1)),
                              int(im.group(2)) if im.group(2) else None, missing_images)
                )
                continue
            bp = doc.add_paragraph()
            bp.paragraph_format.left_indent = Cm(0.8)
            bp.paragraph_format.space_after = Pt(1)
            set_run_font(bp.add_run(f"[{ytag(yr)}] "), 9, color=GRAY)
            if correct and choice_marker(line) in correct:
                set_run_font(bp.add_run(line), 10, bold=True, color=BLUE)
            else:
                set_run_font(bp.add_run(line), 10)
            paras.append(bp)
    if q.get("note"):
        np_ = doc.add_paragraph()
        np_.paragraph_format.left_indent = Cm(0.4)
        np_.paragraph_format.space_after = Pt(1)
        set_run_font(np_.add_run(f"※ 병합 공시: {q['note']}"), 9, italic=True, color=GRAY)
        paras.append(np_)

    # ---- 정답 포함 버전: 해설(객관식) / 키워드 답안(서술형)
    ans = q.get("_answer")
    if ans:
        if ans.get("explanation"):
            ep = doc.add_paragraph()
            ep.paragraph_format.left_indent = Cm(0.4)
            ep.paragraph_format.space_before = Pt(3)
            ep.paragraph_format.space_after = Pt(1)
            set_run_font(ep.add_run("▸ "), 9.5, bold=True, color=BLUE)
            set_run_font(ep.add_run(ans["explanation"]), 9.5, color=BLUE)
            paras.append(ep)
        if ans.get("answer_lines"):
            hp = doc.add_paragraph()
            hp.paragraph_format.left_indent = Cm(0.4)
            hp.paragraph_format.space_before = Pt(3)
            hp.paragraph_format.space_after = Pt(1)
            set_run_font(hp.add_run("▸ 답"), 9.5, bold=True, color=BLUE)
            paras.append(hp)
            for line in ans["answer_lines"]:
                ap_ = doc.add_paragraph()
                ap_.paragraph_format.left_indent = Cm(0.8)
                ap_.paragraph_format.space_after = Pt(1)
                set_run_font(ap_.add_run(f"- {line}"), 10, bold=True, color=BLUE)
                paras.append(ap_)
        if ans.get("uncertain"):
            up = doc.add_paragraph()
            up.paragraph_format.left_indent = Cm(0.4)
            up.paragraph_format.space_after = Pt(1)
            set_run_font(up.add_run("(정답 불확실 — 근거 자료에서 확정하지 못함)"),
                         9, italic=True, color=GRAY)
            paras.append(up)
    keep_block(paras)


def render_section_heading(doc, text, size=13):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(6)
    set_run_font(p.add_run(text), size, bold=True)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:color"), "999999")
    pBdr.append(bottom)
    pPr.append(pBdr)
    return p


# ---------------------------------------------------------------- main build
def document_lines(doc, elements=None):
    """표 셀을 포함한 문서 순서로 텍스트를 읽는다. 빈 배치 문단은 제외."""
    roots = elements if elements is not None else list(doc.element.body)
    return [p.text for root in roots for element in root.iter(qn("w:p"))
            for p in [Paragraph(element, doc)] if p.text]


def expected_question_lines(q, author_label=False, page_mode=False):
    """원문 IR에서 기대 인쇄 문자열을 만든다. 렌더 결과에서 역으로 추출하지 않는다."""
    lines = []
    box = q.get("_context_box")
    if box:
        lines.append((f"{box['label']}\n" if box.get("label") else "") + box["text"])
    lead, stem_blocks = stem_parts(display_lines(q["stem"]))
    stem = "[" + ",".join(ytag(y) for y in q["years"]) + "] " + "\n".join(lead)
    if page_mode:
        stem += f"  ({fmt_pages(q.get('_pages'))})"
    if author_label and q.get("authors"):
        stem += f"  (출제: {', '.join(q['authors'])})"
    lines.extend([stem, source_history(q)])
    for line in [*(line for _, block in stem_blocks for line in block),
                 *(part for source in q["body"] for part in display_lines(source))]:
        text = IMG_RE.sub("", line).strip()
        if text:
            note = NOTE_RE.match(text)
            lines.append(f"[{note.group(1)}]" if note else text)
    if q.get("extra_choices"):
        lines.append("※ 선지 통합 — 아래는 다른 연도 복기에서만 등장한 선지")
        for year, boxed, block in year_statement_blocks(
                (year, part) for year, source in q["extra_choices"] for part in display_lines(source)):
            for line in block:
                if IMG_RE.search(line):
                    lines.append(f"[{ytag(year)}년 복기 이미지]")
                    text = IMG_RE.sub("", line).strip()
                    if text:
                        lines.append(text)
                else:
                    lines.append(f"[{ytag(year)}] {line.strip() if boxed else line}")
    if q.get("note"):
        lines.append(f"※ 병합 공시: {q['note']}")
    answer = q.get("_answer") or {}
    if answer.get("explanation"):
        lines.append("▸ " + answer["explanation"])
    if answer.get("answer_lines"):
        lines.append("▸ 답")
        lines.extend("- " + line for line in answer["answer_lines"])
    if answer.get("uncertain"):
        lines.append("(정답 불확실 — 근거 자료에서 확정하지 못함)")
    return lines
