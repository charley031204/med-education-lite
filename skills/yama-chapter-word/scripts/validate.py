"""Check the output: the IR id set and the built Word file (WORD_FORMAT §7).

    python validate.py ir --ir ir.json --csv questions.csv
    python validate.py docx --ir ir.json --plan plan.json --docx out.docx \
        --merges merges.json [--prof-years prof_years.json] [--csv questions.csv] \
        [--judgments judgments.csv]

Failures (verdict CHECK) are output checks: Word format values, cover scope, question id
coverage, history lines, the merge decision file (it must be made from this IR: ir_sha256),
merge notices, hidden answer/meta/memo lines, answer or explanation text in the Word,
year labels of one exam (plain '23' next to '23(k)'), section order, a page break before
every section after the first and before every item with "page_break_before" (topic
change), keep chains and the Word layout QC. With --csv: CSV id set = IR id set.
With --judgments (BUILDER_INPUT §5) only id correspondence fails: every plan id has a row
marked included, every included row is in the plan, no id has two rows, and with --csv
every CSV id has a row. The other judgment checks are warnings: a judged row without a
class or basis, an exclusion reason that is not individual, a partial or unclear row in
the plan without a user answer or an own decision, an own decision ("자체 판정") that does not
start with 포함 or 제외, and an own decision 제외 on a row marked included. Input-side signals (review lines,
set-question context, question flags, item order) are warnings: the LLM reads them and decides.

prof_years.json (optional; written during selection):
    {"professor": "<name>", "topic": "<topic>",
     "years": {"25": "own", "23(2)": "other", "23(1)": "mixed", "연도미상": "unknown"}}
Keys are printed year labels (IR `year`). "own" = the professor taught this topic that year.
A main item needs one member year that is "own" or "mixed", or "override": "<reason>".
An other item must have no "own" member year.

Exit code 0 means verdict OK. Warnings do not change the verdict.
"""
import argparse
import collections
import csv
import hashlib
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from docx import Document  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

from yama_ir import (FORMAT_REVISION, choice_order_differs, cover_round, exam_category,  # noqa: E402
                     exam_round, history_line, index_ir, load_ir, printable_lines, sort_members,
                     year_key, year_sitting)

from yama_layout import iter_paragraphs  # noqa: E402

HIDDEN_KINDS = ("answer", "meta", "memo")

TITLE_RE = re.compile(r"^(.+?)\s+(\S+)\s+기출\s+야마$")
# A Word line that starts with an answer, explanation or grading label (WORD_FORMAT §3.1).
# Only the line head is checked: a stem may contain the word "정답" inside its text.
ANSWER_LABELS = r"(?:정답|답|모범\s*답안?|답안|해설|채점(?:\s*기준)?|배점|수기\s*표시|원문\s*표시|검토용\s*답|공식\s*답표?)"
ANSWER_HEAD_RE = re.compile(rf"^\s*(?:[\[(<]\s*{ANSWER_LABELS}\s*[\])>]|\**\s*{ANSWER_LABELS}\s*\**\s*[:：])")
JUDGMENT_COLUMNS = ("id", "후보", "분류", "포함", "근거", "강의록 근거 쪽")
SAME_REASON_RE = re.compile(r"위와\s*같|상동|같은\s*사유|ditto", re.I)
EXPECTED = {"page_w_cm": 21.0, "page_h_cm": 29.7, "margin_twips": 1247, "normal_pt": 10.5,
            "line_spacing": 1.05, "title_pt": 16, "subtitle_pt": 13, "meta_pt": 9, "stem_pt": 10.5,
            "history_pt": 9, "gray": "555555"}


def number_key(text):
    match = re.fullmatch(r"(\d+)(?:-(\d+))?", (text or "").replace("\\", "").strip())
    return (int(match.group(1)), int(match.group(2) or 0)) if match else None


def stem_covers(stem_row, child):
    """True when a shared_stem row's number or range covers the child's source_no."""
    child_no = (child.get("source_no") or "").strip()
    child_key = number_key(child_no)
    if child_key is None:
        return False
    own_no = (stem_row.get("source_no") or "").replace("\\", "").strip()
    if "-" in child_no and child_no.split("-")[0] == own_no:
        return True
    ranges = [own_no] + re.findall(r"\[([^\]]*~[^\]]*)\]", stem_row.get("stem", "").replace("\\", ""))
    for text in ranges:
        if "~" not in text:
            continue
        low, high = (number_key(part) for part in text.split("~", 1))
        if low is None or high is None:
            continue
        if low[1] == 0 and high[1] == 0:
            if low[0] <= child_key[0] <= high[0]:
                return True
        elif low <= child_key <= high:
            return True
    return False


def shared_stem_of(q, questions):
    """Return the shared_stem row of q: the nearest earlier shared_stem row in the same
    rawmd and heading path whose number or range covers q. None when there is none."""
    if q.get("type") == "shared_stem":
        return None
    index = next(i for i, item in enumerate(questions) if item["id"] == q["id"])
    for item in reversed(questions[:index]):
        if item["rawmd"] != q["rawmd"] or item.get("heading_path") != q.get("heading_path"):
            return None
        if item.get("type") == "shared_stem":
            return item if stem_covers(item, q) else None
    return None


def year_label_conflicts(questions):
    """Exams (year, round, category) that print both the plain label and a '(k)' label."""
    labels = {}
    for q in questions:
        year = year_key(q.get("year"))
        if year is None:
            continue
        key = (f"{year:02d}", exam_round(q.get("round_raw")), exam_category(q.get("type")))
        labels.setdefault(key, set()).add(q["year"])
    return [{"exam": " ".join(part or "(차수 없음)" for part in key), "labels": sorted(found)}
            for key, found in sorted(labels.items())
            if any("(" in label for label in found) and any("(" not in label for label in found)]


def forced_hidden_lines(by_id, ids):
    """Answer, memo and meta lines that would print (an override "print" on them). WORD_FORMAT §3.1."""
    return [{"id": qid, "line": index, "kind": line["kind"]} for qid in ids if qid in by_id
            for index, line in enumerate(by_id[qid]["lines"])
            if line["kind"] in HIDDEN_KINDS and line.get("print", True)]


def emit(result):
    print(json.dumps(result, ensure_ascii=False, indent=2))
    raise SystemExit(0 if result["verdict"] == "OK" else 1)


def check_ir(args):
    ir = load_ir(args.ir)
    with open(args.csv, encoding="utf-8-sig", newline="") as handle:
        csv_ids = [row["id"] for row in csv.DictReader(handle)]
    ir_ids = [q["id"] for q in ir["questions"]]
    subq_bad = [line["anchor"] for q in ir["questions"] for line in q["lines"]
                if line["kind"] == "subq" and not line["anchor"].startswith(q["id"] + "-")]
    leaks = [{"id": q["id"], "text": line.get("text", "")[:60]} for q in ir["questions"] for line in q["lines"]
             if line.get("print", True) and line["kind"] in HIDDEN_KINDS]
    printed_corrections = [{"id": q["id"], "text": line.get("text", "")[:60]} for q in ir["questions"]
                           for line in q["lines"] if line.get("print", True) and line["kind"] == "correction"]
    failures = {
        "csv_ids_missing_in_ir": sorted(set(csv_ids) - set(ir_ids)),
        "ir_ids_not_in_csv": sorted(set(ir_ids) - set(csv_ids)),
        "duplicate_ir_ids": sorted({i for i in ir_ids if ir_ids.count(i) > 1}) if len(ir_ids) != len(set(ir_ids)) else [],
        "subquestion_parent_mismatch": subq_bad,
        "printed_answer_or_meta_lines": leaks,
        "missing_images": ir["images"].get("missing", []),
        "year_label_inconsistent": year_label_conflicts(ir["questions"]),
    }
    warnings = {k: v for k, v in (("printed_correction_lines", printed_corrections),
                                  ("year_review_open", ir.get("year_review", []))) if v}
    counts = {"csv_rows": len(csv_ids), "ir_questions": len(ir_ids),
              "per_source": {s["rawmd"]: s["question_lines"] for s in ir["sources"]},
              "subquestions": sum(line["kind"] == "subq" for q in ir["questions"] for line in q["lines"]),
              "choices": sum(line["kind"] == "choice" for q in ir["questions"] for line in q["lines"]),
              "hidden_answer_lines": sum(line["kind"] == "answer" for q in ir["questions"] for line in q["lines"]),
              "hidden_meta_lines": sum(line["kind"] == "meta" for q in ir["questions"] for line in q["lines"]),
              "review_lines": sum(bool(line.get("review")) for q in ir["questions"] for line in q["lines"])}
    emit({"check": "ir", "counts": counts, "failures": {k: v for k, v in failures.items() if v},
          "warnings": warnings, "verdict": "OK" if not any(failures.values()) else "CHECK"})


def font_pt(paragraph):
    sizes = [run.font.size.pt for run in paragraph.runs if run.font.size is not None]
    return max(sizes, default=None)


def run_color(paragraph):
    for run in paragraph.runs:
        if run.font.color is not None and run.font.color.type is not None:
            return str(run.font.color.rgb)
    return None


def plan_items(plan):
    for section in plan["sections"]:
        for item in section["items"]:
            if "ids" in item:
                yield section.get("kind", "main"), item


def merge_checks(groups, items):
    """Return (failures, counts) for the merge groups against the plan items.

    The id-set checks keep approved merges and printed items in step. The LLM review
    checks (references/MERGE.md §3) block a group with two or more members in the plan when it has
    no final decision ("pending", "ask_user" or none), an empty reason, or no
    "reviewed_by": "llm" (the script decision alone is not enough).
    """
    failures = {}
    approved = [g for g in groups if g.get("decision") == "merge"]
    item_of = {qid: index for index, (_, item) in enumerate(items) for qid in item["ids"]}
    missed = []
    for group in approved:
        present = [q for q in group["members"] if q in item_of]
        if len(present) >= 2 and len({item_of[q] for q in present}) > 1:
            missed.append({"group": group.get("group"), "members": present})
    unapproved = [item["ids"] for _, item in items if len(item["ids"]) > 1
                  and not any(set(item["ids"]) <= set(g["members"]) for g in approved)]
    # LLM merge review (references/MERGE.md §3): every group with two or more members in the plan needs
    # a final decision, a reason and the LLM review.
    touching = [g for g in groups if len([q for q in g["members"] if q in item_of]) >= 2]
    undecided = [{"group": g.get("group"), "decision": g.get("decision")} for g in touching
                 if g.get("decision") not in ("merge", "separate")]
    no_reason = [g.get("group") for g in touching if not str(g.get("reason") or "").strip()]
    not_reviewed = [g.get("group") for g in touching if g.get("reviewed_by") != "llm"]
    counts = {"merged_items": sum(len(item["ids"]) > 1 for _, item in items),
              "approved_groups_touching_plan": sum(1 for g in approved if g in touching),
              "groups_touching_plan": len(touching)}
    for key, value in (("merge_missed", missed), ("unapproved_merge", unapproved),
                       ("merge_undecided", undecided), ("merge_reason_missing", no_reason),
                       ("merge_not_reviewed", not_reviewed)):
        if value:
            failures[key] = value
    return failures, counts


def image_signature(q, group):
    """SHA-256 values from merges.json when every image of the member has one, else file names."""
    recorded = ((group or {}).get("images") or {}).get(q["id"])
    if recorded and all(image.get("sha256") for image in recorded):
        return tuple(sorted(image["sha256"] for image in recorded))
    return tuple(sorted(image["file"] for line in printable_lines(q) if line["kind"] == "image"
                        for image in line["images"]))


def required_notices(members, group):
    """Notice keywords that a merged item must print (WORD_FORMAT §4). members: latest first."""
    needed = []
    # Same rule as the builder: choices paired by similarity, another order than members[0].
    if choice_order_differs(members):
        needed.append("선지 순서")
    signatures = {image_signature(q, group) for q in members}
    if image_signature(members[0], group) and len(signatures) > 1:
        needed.append("이미지")
    return needed


def merge_notice_checks(doc, stems, items, by_id, groups):
    """A merged item prints the notice for a different choice order and for different images.
    A plan merge_note replaces the automatic notice and passes."""
    stem_nodes = [p._p for p in stems]
    notices, current = [[] for _ in stem_nodes], -1
    for p in iter_paragraphs(doc):
        if current + 1 < len(stem_nodes) and p._p is stem_nodes[current + 1]:
            current += 1
        elif current >= 0 and p.text.startswith("※ 병합 공시"):
            notices[current].append(p.text)
    missing = []
    for index, (_, item) in enumerate(items):
        if len(item["ids"]) < 2 or item.get("merge_note") or not all(q in by_id for q in item["ids"]):
            continue
        members = sort_members([by_id[q] for q in item["ids"]])
        group = next((g for g in groups if set(item["ids"]) <= set(g["members"])), None)
        printed = " ".join(notices[index]) if index < len(notices) else ""
        lacking = [word for word in required_notices(members, group) if word not in printed]
        if lacking:
            missing.append({"ids": item["ids"], "missing_notice": lacking})
    return missing


def read_judgments(path):
    with open(path, encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        return list(reader.fieldnames or []), list(reader)


def own_decision(row):
    """The decision word of the "자체 판정" cell ("포함: <사유>" -> "포함"); "" when empty."""
    return re.split(r"[:：\s]", (row.get("자체 판정") or "").strip(), maxsplit=1)[0]


def judgment_checks(path, plan_ids, csv_ids):
    """Return (failures, warnings, counts) for the judgment table (BUILDER_INPUT §5)."""
    columns, rows = read_judgments(path)
    failures, warnings = {}, {}
    absent = [c for c in JUDGMENT_COLUMNS if c not in columns]
    if absent:
        return {"judgments_columns_missing": absent}, {}, {"judgment_rows": len(rows)}
    yes = lambda value: (value or "").strip() == "예"  # noqa: E731
    by_id = {}
    for row in rows:
        by_id.setdefault(row["id"].strip(), []).append(row)
    judged = [r for r in rows if yes(r["후보"])]
    excluded = [r for r in judged if not yes(r["포함"])]
    reasons = collections.Counter(" ".join(r["근거"].split()) for r in excluded)
    plan_set = set(plan_ids)
    # Id correspondence: these fail.
    checks = {
        "judgments_duplicate_ids": sorted(i for i, found in by_id.items() if len(found) > 1),
        "plan_ids_not_judged": [q for q in plan_ids if q not in by_id],
        "plan_ids_not_included": [q for q in plan_ids if q in by_id and not yes(by_id[q][0]["포함"])],
        "included_not_in_plan": [r["id"] for r in rows if yes(r["포함"]) and r["id"].strip() not in plan_set],
        "csv_ids_not_judged": sorted(set(csv_ids) - set(by_id)) if csv_ids is not None else [],
    }
    failures.update({k: v for k, v in checks.items() if v})
    # Judgment content: these are warnings. Without a user answer the LLM decides itself and
    # writes the decision in "자체 판정" (references/SELECTION.md §2).
    notes = {
        "judged_without_basis": [r["id"] for r in judged if not r["분류"].strip() or not r["근거"].strip()],
        "exclusion_reason_not_individual": [
            r["id"] for r in excluded if r["근거"].strip() and (
                reasons[" ".join(r["근거"].split())] > 1 or SAME_REASON_RE.search(r["근거"]))],
        "partial_or_unclear_without_decision": [
            q for q in plan_ids if q in by_id and by_id[q][0]["분류"].strip() != "완전"
            and not (by_id[q][0].get("사용자 확인") or "").strip()
            and not (by_id[q][0].get("자체 판정") or "").strip()],
        "included_without_lecture_page": [r["id"] for r in rows if yes(r["포함"]) and not r["강의록 근거 쪽"].strip()],
        "own_decision_value_unknown": [r["id"] for r in rows if own_decision(r) not in ("", "포함", "제외")],
        "own_decision_conflicts_inclusion": [r["id"] for r in rows if own_decision(r) == "제외" and yes(r["포함"])],
    }
    warnings.update({k: v for k, v in notes.items() if v})
    counts = {"judgment_rows": len(rows), "judged_rows": len(judged),
              "included_rows": sum(yes(r["포함"]) for r in rows), "excluded_judged_rows": len(excluded)}
    return failures, warnings, counts


def year_rank(label):
    year = year_key(label)
    if year is None:
        return (-1, 0)
    return (year + (1900 if year >= 70 else 2000), year_sitting(label))


ORDER_MODES = ("year_page", "lecture_page", "custom")


def page_order_breaks(plan, by_id):
    """Items that break the order rule of references/ARRANGEMENT_OUTPUT.md §10, per section. plan "arrangement":
    "year_page" (default): exam year latest first, then lecture page ascending.
    "lecture_page" (requested lecture order): lecture page ascending, then exam year latest first.
    "custom": another requested order; nothing is checked.
    The exam year of a merged item is its latest member. An item without "pages" (p.미상) goes
    last in its year group ("year_page") or last in the section ("lecture_page")."""
    if "order" in plan and "arrangement" not in plan:
        return [{"order": plan["order"], "error": "the plan field 'order' is now 'arrangement'"}]
    mode = plan.get("arrangement") or "year_page"
    if mode not in ORDER_MODES:
        return [{"arrangement": mode, "error": f"unknown arrangement; use one of {list(ORDER_MODES)}"}]
    if mode == "custom":
        return []
    breaks = []
    for section in plan["sections"]:
        entries = [item for item in section["items"] if "ids" in item]
        keys = []
        for item in entries:
            latest = max((year_rank(by_id[q]["year"]) for q in item["ids"] if q in by_id), default=(-1, 0))
            year = tuple(-part for part in latest)
            page = (0, min(item["pages"])) if item.get("pages") else (1, 0)
            keys.append((year, page) if mode == "year_page" else (page, year))
        for before, after, item in zip(keys, keys[1:], entries[1:]):
            if after < before:
                breaks.append({"ids": item["ids"], "pages": item.get("pages", [])})
    return breaks


def page_breaks_before_blocks(doc):
    """Block index -> True when a page break sits between the previous item block and this one.
    Item blocks are the YL_Block_NNNNN bookmarks of the layout module, in plan order."""
    seen, result = False, {}
    for node in doc.element.body.iter(qn("w:p")):
        for start in node.iter(qn("w:bookmarkStart")):
            name = start.get(qn("w:name"), "")
            if name.startswith("YL_Block_"):
                result[int(name[len("YL_Block_"):])] = seen
                seen = False
        if any(br.get(qn("w:type")) == "page" for br in node.iter(qn("w:br"))):
            seen = True
    return result


def required_page_breaks(plan):
    """Plan question-item indexes that must start on a new page (WORD_FORMAT §2): the first item
    of every section after the first, and inside a section an item with "page_break_before" or
    the first item after a heading item with "page_break_before". The flag before the first
    question item of a section is ignored, like the builder does."""
    required, index = [], 0
    for section_index, section in enumerate(plan["sections"]):
        first, pending = True, False
        for item in section["items"]:
            if "ids" not in item:
                pending = pending or (not first and bool(item.get("page_break_before")))
                continue
            if (first and section_index > 0) or (not first and (pending or item.get("page_break_before"))):
                required.append(index)
            first, pending = False, False
            index += 1
    return required


def check_docx(args):
    ir = load_ir(args.ir)
    by_id = index_ir(ir)
    plan = json.loads(Path(args.plan).read_text(encoding="utf-8"))
    merges = json.loads(Path(args.merges).read_text(encoding="utf-8"))
    doc = Document(args.docx)
    failures, warnings, counts = {}, {}, {}
    ir_sha = hashlib.sha256(Path(args.ir).read_bytes()).hexdigest()
    if merges.get("ir_sha256") != ir_sha:
        failures["merges_ir_mismatch"] = [f"merges.json ir_sha256 {str(merges.get('ir_sha256'))[:12]} != IR "
                                          f"{ir_sha[:12]}; rerun merge_questions.py --previous on this IR"]

    # 1. Format values
    section = doc.sections[0]
    normal = doc.styles["Normal"]
    rfonts = normal.element.rPr.rFonts if normal.element.rPr is not None else None
    fmt = {
        "page_w_cm": round(section.page_width.cm, 2), "page_h_cm": round(section.page_height.cm, 2),
        "margins_twips": sorted({round(getattr(section, side).twips) for side in
                                 ("top_margin", "bottom_margin", "left_margin", "right_margin")}),
        "normal_font": normal.font.name,
        "normal_east_asia": rfonts.get(qn("w:eastAsia")) if rfonts is not None else None,
        "normal_pt": normal.font.size.pt if normal.font.size else None,
        "line_spacing": normal.paragraph_format.line_spacing,
        "page_field": "PAGE" in section.footer._element.xml,
    }
    paragraphs = [p for p in iter_paragraphs(doc) if p.text.strip()]
    cover = paragraphs[:3]
    fmt["cover"] = [{"text": p.text[:40], "pt": font_pt(p), "center": p.alignment == WD_ALIGN_PARAGRAPH.CENTER,
                     "bold": any(r.bold for r in p.runs)} for p in cover]
    counts["format"] = fmt
    bad = []
    if abs(fmt["page_w_cm"] - 21.0) > .05 or abs(fmt["page_h_cm"] - 29.7) > .05:
        bad.append("page size is not A4 portrait")
    if any(abs(m - EXPECTED["margin_twips"]) > 2 for m in fmt["margins_twips"]):
        bad.append("margins are not 2.2 cm")
    if fmt["normal_font"] != "Times New Roman" or fmt["normal_east_asia"] != "바탕" or fmt["normal_pt"] != 10.5:
        bad.append("Normal style is not Times New Roman / 바탕 10.5 pt")
    if not fmt["line_spacing"] or abs(float(fmt["line_spacing"]) - 1.05) > .01:
        bad.append("Normal line spacing is not 1.05")
    if not fmt["page_field"]:
        bad.append("footer PAGE field is missing")
    sizes = [c["pt"] for c in fmt["cover"]]
    if sizes != [16, 13, 9] or not all(c["center"] for c in fmt["cover"]):
        bad.append(f"cover lines are not 16/13/9 pt centered: {sizes}")
    if not TITLE_RE.match(cover[0].text.strip()):
        bad.append("title does not match '<과목> <범위> 기출 야마'")
    if not cover[1].text.strip().endswith("교수님)"):
        bad.append("subtitle does not end with '(<교수> 교수님)'")
    if bad:
        failures["format"] = bad
    # Cover scope must match the rounds of the printed questions (WORD_FORMAT §2).
    title = TITLE_RE.match(cover[0].text.strip())
    rounds = sorted({cover_round(by_id[qid].get("round_raw")) for _, item in plan_items(plan)
                     for qid in item["ids"] if qid in by_id} - {""})
    counts["cover_rounds"] = rounds
    if title:
        scope = title.group(2)
        if len(rounds) > 1 and scope != "합본":
            failures["cover_scope"] = [f"cover scope '{scope}' but the questions have rounds {rounds}; use '합본'"]
        elif len(rounds) == 1 and re.fullmatch(r"\d+차", scope) and scope != rounds[0]:
            failures["cover_scope"] = [f"cover scope '{scope}' but all questions are {rounds[0]}"]
        elif len(rounds) == 1 and scope == "합본":
            warnings["cover_scope"] = [f"cover scope '합본' but all questions are {rounds[0]}"]
    else:
        warnings["cover_scope_unchecked"] = [f"title '{cover[0].text.strip()[:40]}' is not "
                                             "'<과목> <범위> 기출 야마'; the cover scope was not checked"]

    # 2. Items, history lines and id coverage
    items = list(plan_items(plan))
    plan_ids = [qid for _, item in items for qid in item["ids"]]
    stems = [p for p in paragraphs[3:] if re.match(r"^\[(?:\d{2}(?:\(\d+\))?|연도미상)(?:,(?:\d{2}(?:\(\d+\))?|연도미상))*\] ", p.text)
             and any(r.bold for r in p.runs)]
    histories = [p for p in paragraphs if p.text.startswith("※ 출제 이력: ")]
    expected_histories = [history_line(sort_members([by_id[q] for q in item["ids"]])) for _, item in items
                          if all(q in by_id for q in item["ids"])]
    counts.update({"plan_items": len(items), "plan_question_ids": len(plan_ids),
                   "docx_stems": len(stems), "docx_history_lines": len(histories)})
    id_failures = {
        "unknown_ids": [q for q in plan_ids if q not in by_id],
        "duplicate_ids": sorted({q for q in plan_ids if plan_ids.count(q) > 1}),
        "stem_count_mismatch": [] if len(stems) == len(items) else [f"{len(stems)} != {len(items)}"],
        "history_mismatch": [] if [p.text for p in histories] == expected_histories else
        [f"first difference at item {next((i for i, (a, b) in enumerate(zip([p.text for p in histories], expected_histories)) if a != b), min(len(histories), len(expected_histories)))}"],
        "stem_format": [p.text[:30] for p in stems if font_pt(p) != EXPECTED["stem_pt"]],
        "history_format": [p.text[:30] for p in histories
                           if font_pt(p) != EXPECTED["history_pt"] or run_color(p) != EXPECTED["gray"]],
    }
    failures.update({k: v for k, v in id_failures.items() if v})

    # 3. Merge checks
    merge_failures, merge_counts = merge_checks(merges["groups"], items)
    failures.update(merge_failures)
    counts.update(merge_counts)
    if len(stems) == len(items):
        notice_missing = merge_notice_checks(doc, stems, items, by_id, merges["groups"])
        if notice_missing:
            failures["merge_notice_missing"] = notice_missing

    # 4. Hidden source lines must not print
    hidden = {line.get("text", "").strip() for q in (by_id[i] for i in plan_ids if i in by_id)
              for line in q["lines"] if line["kind"] in HIDDEN_KINDS + ("correction",)
              and not line.get("print", True) and line.get("text", "").strip()}
    leaked = [p.text[:60] for p in paragraphs if p.text.strip() in hidden]
    counts["hidden_lines_checked"] = len(hidden)
    if leaked:
        failures["hidden_line_printed"] = leaked
    # Answer, explanation and grading labels at a line head must not print (WORD_FORMAT §3.1).
    texts = [p.text for p in paragraphs]
    answer_text = [line[:60] for text in texts for line in text.split("\n") if ANSWER_HEAD_RE.match(line)]
    if answer_text:
        failures["answer_text_printed"] = answer_text
    forced = forced_hidden_lines(by_id, plan_ids)
    if forced:
        failures["hidden_kind_printed"] = forced

    # 5. Section order: main before other, other heading names 타교수
    kinds = [kind for kind, _ in items]
    if "other" in kinds and "main" in kinds[kinds.index("other"):]:
        failures["section_order"] = ["a main item follows the other-professor section"]
    other_sections = [s for s in plan["sections"] if s.get("kind") == "other"]
    if any("타교수" not in (s.get("heading") or "").replace(" ", "") for s in other_sections):
        failures.setdefault("section_order", []).append("other-professor heading lacks '타교수'")
    counts["main_items"] = kinds.count("main")
    counts["other_items"] = kinds.count("other")

    # 6. Professor-year consistency (optional)
    if args.prof_years:
        years = json.loads(Path(args.prof_years).read_text(encoding="utf-8"))["years"]
        mismatch = []
        for kind, item in items:
            statuses = {years.get(by_id[q]["year"], "unknown") for q in item["ids"] if q in by_id}
            if kind == "main" and not statuses & {"own", "mixed"} and not item.get("override"):
                mismatch.append({"ids": item["ids"], "kind": kind, "statuses": sorted(statuses)})
            if kind == "other" and "own" in statuses:
                mismatch.append({"ids": item["ids"], "kind": kind, "statuses": sorted(statuses)})
        if mismatch:
            failures["professor_year_mismatch"] = mismatch

    # 7. Keep chain must break at item boundaries. Each item is one YL_Block_* bookmark.
    #    Inside an item every paragraph but the last keeps with the next one.
    root = doc.element.body
    block_ids = {node.get(qn("w:id")) for node in root.iter(qn("w:bookmarkStart"))
                 if node.get(qn("w:name"), "").startswith("YL_Block_")}
    chained, inner_breaks = 0, 0
    for node in root.iter(qn("w:p")):
        ends = {end.get(qn("w:id")) for end in node.iter(qn("w:bookmarkEnd"))} & block_ids
        keep = node.find(f"{qn('w:pPr')}/{qn('w:keepNext')}")
        keeps = keep is not None and keep.get(qn("w:val")) not in ("0", "false")
        if ends and keeps:
            chained += 1
    for start in root.iter(qn("w:bookmarkStart")):
        if start.get(qn("w:id")) not in block_ids:
            continue
        inside, paragraphs = False, []
        for node in root.iter(qn("w:p")):
            ids = {s.get(qn("w:id")) for s in node.iter(qn("w:bookmarkStart"))}
            if start.get(qn("w:id")) in ids:
                inside = True
            if inside:
                paragraphs.append(node)
                if start.get(qn("w:id")) in {e.get(qn("w:id")) for e in node.iter(qn("w:bookmarkEnd"))}:
                    break
        for node in paragraphs[:-1]:
            keep = node.find(f"{qn('w:pPr')}/{qn('w:keepNext')}")
            if keep is None or keep.get(qn("w:val")) in ("0", "false"):
                inner_breaks += 1
    counts.update({"item_blocks": len(block_ids), "boundary_keep_chains": chained,
                   "inner_keep_breaks": inner_breaks})
    if chained:
        failures["boundary_keep_chain"] = [f"{chained} item boundaries keep with the next item"]
    if inner_breaks:
        failures["inner_keep_break"] = [f"{inner_breaks} paragraphs inside items do not keep with the next"]
    if len(block_ids) != len(items):
        failures["item_block_count"] = [f"{len(block_ids)} blocks != {len(items)} items"]
    # A new page before every section after the first and before a topic change (WORD_FORMAT §2).
    breaks_before = page_breaks_before_blocks(doc)
    required = required_page_breaks(plan)
    counts["required_page_breaks"] = len(required)
    missing_breaks = [items[i][1]["ids"] for i in required if i < len(items) and not breaks_before.get(i)]
    if missing_breaks:
        failures["topic_page_break_missing"] = missing_breaks

    # 8. Layout QC binding
    qc_path = Path(args.docx).with_suffix(".layout-qc.json")
    if qc_path.is_file():
        qc = json.loads(qc_path.read_text(encoding="utf-8"))
        current = hashlib.sha256(Path(args.docx).read_bytes()).hexdigest()
        counts["layout"] = {"verdict": qc.get("verdict"), "format_revision": qc.get("format_revision"),
                            "word_status": qc.get("word", {}).get("status"),
                            "spans_pages": qc.get("word", {}).get("spans_pages"),
                            "pages": qc.get("word", {}).get("pages"), "sha_match": qc.get("document_sha256") == current}
        if qc.get("verdict") != "OK" or qc.get("document_sha256") != current \
                or qc.get("format_revision") != FORMAT_REVISION:
            failures["layout_qc"] = [counts["layout"]]
    else:
        failures["layout_qc"] = ["layout-qc.json is missing"]

    # 9. Set questions: the case text or image of a question can sit at the end of the
    #    previous block. A line without a decision (override or context box) is a warning.
    previous = {}
    for before, q in zip([None] + ir["questions"][:-1], ir["questions"]):
        previous[q["id"]] = before if before and before["rawmd"] == q["rawmd"] else None
    unresolved = []
    for _, item in items:
        if not all(qid in by_id for qid in item["ids"]):
            continue
        for q in sort_members([by_id[qid] for qid in item["ids"]])[:1]:
            qid = q["id"]
            own = [i for i, line in enumerate(q["lines"])
                   if line.get("review") == "image_after_choices" and "override" not in line]
            before = previous.get(qid)
            context = item.get("context") or {}
            carried = []
            for i, line in enumerate(before["lines"] if before else []):
                if "override" in line:
                    continue
                if line.get("trailing") and not context:
                    carried.append(i)
                elif line.get("review") == "image_after_choices" and not (
                        {image["file"] for image in line["images"]} <= set(context.get("images", []))):
                    carried.append(i)
            stem_row = shared_stem_of(q, ir["questions"])
            missing_stem = stem_row is not None and stem_row["id"] not in plan_ids and not context
            if own or carried or missing_stem:
                unresolved.append({"id": qid, "own_image_lines": own,
                                   "previous_id": before["id"] if carried else None,
                                   "previous_lines": carried,
                                   "shared_stem_id": stem_row["id"] if missing_stem else None})
    counts["set_context_checks"] = len(items)
    if unresolved:
        warnings["set_context_unresolved"] = unresolved

    # 10. Year labels: one exam must not print both '23' and '23(k)' (WORD_FORMAT §3.2).
    plan_exams = {(year_key(by_id[q]["year"]), exam_round(by_id[q].get("round_raw")),
                   exam_category(by_id[q].get("type"))) for q in plan_ids if q in by_id}
    conflicts = [c for c in year_label_conflicts(ir["questions"])
                 if any(c["exam"] == " ".join([f"{y:02d}" if y is not None else "", r or "(차수 없음)", k])
                        for y, r, k in plan_exams)]
    if conflicts:
        failures["year_label_inconsistent"] = conflicts

    # Warnings: review items inside the selected questions
    review = [{"id": q, "line": i, "reason": line.get("review", line["kind"]), "print": line.get("print", True)}
              for q in plan_ids if q in by_id for i, line in enumerate(by_id[q]["lines"])
              if (line.get("review") or line["kind"] == "correction") and "override" not in line]
    flags = {q: by_id[q]["flags"] for q in plan_ids if q in by_id and set(by_id[q]["flags"]) - {"trailing_hidden"}}
    if review:
        warnings["unresolved_review_lines"] = review
    if flags:
        warnings["question_flags"] = flags
    items_without_basis = [item["ids"][0] for _, item in items if not item.get("basis")]
    if items_without_basis:
        warnings["items_without_basis"] = len(items_without_basis)
    # Headings print year labels like the tags ("23(2) 1차 MCQ"), not the raw suffix ("2023-2").
    headings = [s.get("heading") or "" for s in plan["sections"]] + [
        item["heading"] for s in plan["sections"] for item in s["items"] if "heading" in item]
    raw_suffix = [h for h in headings if re.search(r"(?<!\d)(?:20)?\d{2}-[1-9](?!\d)", h)]
    if raw_suffix:
        warnings["heading_raw_year_suffix"] = raw_suffix
    order_breaks = page_order_breaks(plan, by_id)
    if order_breaks:
        warnings["page_order_breaks"] = order_breaks

    # 11. Id correspondence with the question CSV and the judgment table (both optional).
    csv_ids = None
    if getattr(args, "csv", None):
        with open(args.csv, encoding="utf-8-sig", newline="") as handle:
            csv_ids = [row["id"] for row in csv.DictReader(handle)]
        ir_ids = [q["id"] for q in ir["questions"]]
        for key, value in (("csv_ids_missing_in_ir", sorted(set(csv_ids) - set(ir_ids))),
                           ("ir_ids_not_in_csv", sorted(set(ir_ids) - set(csv_ids)))):
            if value:
                failures[key] = value
        counts["csv_rows"] = len(csv_ids)
    if getattr(args, "judgments", None):
        judged_failures, judged_warnings, judged_counts = judgment_checks(args.judgments, plan_ids, csv_ids)
        failures.update(judged_failures)
        warnings.update(judged_warnings)
        counts.update(judged_counts)
    emit({"check": "docx", "counts": counts, "failures": failures, "warnings": warnings,
          "verdict": "OK" if not failures else "CHECK"})


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")  # Korean JSON on cp949 consoles
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    sub = parser.add_subparsers(dest="command", required=True)
    ir = sub.add_parser("ir")
    ir.add_argument("--ir", required=True)
    ir.add_argument("--csv", required=True)
    docx = sub.add_parser("docx")
    docx.add_argument("--ir", required=True)
    docx.add_argument("--plan", required=True)
    docx.add_argument("--docx", required=True)
    docx.add_argument("--merges", required=True)
    docx.add_argument("--prof-years")
    docx.add_argument("--csv")
    docx.add_argument("--judgments")
    args = parser.parse_args()
    {"ir": check_ir, "docx": check_docx}[args.command](args)


if __name__ == "__main__":
    main()
