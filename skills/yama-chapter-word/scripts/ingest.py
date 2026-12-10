"""Build the question IR (yama-ir/1) from a question CSV and rawmd files.

The CSV row is the unit. Each row's `markdown` column points to a rawmd block
anchor (`[[<rawmd stem>#^<id>]]`). A block starts at its `**Q. ...** ^<id>` line.
It ends at the next question line of another CSV id. Before that, it also ends at
the first heading or foreign anchor that follows the block's last sub-question
anchor (`^<id>-...`). Sub-question anchors keep MEQ sessions inside one block.

Every block line gets a kind. The kinds are a default proposal, not a rule. Answer,
mark and score lines, maker memos (`*[제작자 메모: ...]*`, `*[원본 표시: ...]*`) and
`시험일/출제자` lines are kept in the IR but are not printed. A `> 시험메타: 키=값; ...`
line under an exam header (INPUT_SPEC §4.1) applies to every question under that header:
it fixes the year label (see yama_ir.assign_year_labels). Lines that may need a decision
are listed in `review`. The LLM changes print decisions per line with an overrides JSON:
    {"<id>": {"print": [3, 7], "hide": [5]}}   (0-based indexes into lines)

Usage:
    python ingest.py --csv questions.csv --rawmd a.md --rawmd b.md \
        --images "<image folder>" --out ir.json [--overrides overrides.json]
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
from yama_ir import (ANCHOR_RE, ANSWER_WORD_RE, BOLD_LABEL_RE, CHOICE_RE, EXAM_META_RE, FOOTER_RE,  # noqa: E402
                     HEADING_RE, IMG_RE, IR_SCHEMA, MEMO_RE, META_RE, NOT_ANSWER_RE, NOTE_RE, NUMBER_LABEL_RE,
                     PLAIN_ANSWER_WORD_RE, PLAIN_LABEL_RE, PROFESSOR_RE, Q_RE, SOURCE_MARK_RE,
                     REVIEW_WORD_RE, TABLE_RE, TABLE_SEP_RE, assign_year_labels, parse_exam_meta, unescape,
                     year_label)

LINK_RE = re.compile(r"\[\[(?P<file>[^#\]]+)#\^(?P<id>[^\]]+)\]\]")


def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def classify(raw, qid):
    """Return one IR line for a block line (the Q line is handled elsewhere)."""
    text = raw.rstrip()
    line = {"raw": raw}
    if not text.strip():
        return {**line, "kind": "blank", "print": False}
    anchor = ANCHOR_RE.search(text)
    if anchor and anchor.group("id").startswith(qid + "-"):
        body = text[:anchor.start()].strip()
        return {**line, "kind": "subq", "anchor": anchor.group("id"), "text": unescape(body)}
    heading = HEADING_RE.match(text)
    if heading:
        return {**line, "kind": "heading", "level": len(heading.group("level")),
                "text": unescape(heading.group("text")).strip()}
    if EXAM_META_RE.match(text):
        return {**line, "kind": "meta", "print": False, "text": text.strip()}
    if META_RE.match(text):
        prof = PROFESSOR_RE.search(text)
        return {**line, "kind": "meta", "print": False, "text": unescape(text).strip(),
                **({"professor": prof.group(1)} if prof else {})}
    label = BOLD_LABEL_RE.match(text)
    if label and not anchor:
        name = label.group("label")
        if ANSWER_WORD_RE.search(name) and not NOT_ANSWER_RE.search(name):
            return {**line, "kind": "answer", "print": False, "label": name.strip(" :："),
                    "text": unescape(text).strip()}
        if REVIEW_WORD_RE.search(name):
            return {**line, "kind": "correction", "print": False, "label": name.strip(" :："),
                    "text": unescape(text).strip()}
    if SOURCE_MARK_RE.match(text) and not anchor:
        return {**line, "kind": "answer", "print": False, "label": "원문 표시",
                "text": unescape(text).strip()}
    plain = PLAIN_LABEL_RE.match(text)
    if plain and not anchor and not text.startswith((">", "|", "-")):
        name = plain.group("label")
        if PLAIN_ANSWER_WORD_RE.search(name) and not NOT_ANSWER_RE.search(name):
            return {**line, "kind": "answer", "print": False, "label": name.strip(),
                    "text": unescape(text).strip()}
    callout = text.startswith(">")
    body = re.sub(r"^(?:>\s?)+", "", text) if callout else text
    extra = {"callout": True} if callout else {}
    images = IMG_RE.findall(body)
    if images:
        rest = IMG_RE.sub("", body).strip()
        return {**line, "kind": "image", **extra,
                "images": [{"file": name.strip(), "width_px": int(width) if width else None}
                           for name, width in images],
                **({"text": unescape(rest)} if rest else {})}
    stripped = body.strip()
    if not stripped:
        return {**line, "kind": "blank", "print": False}
    if MEMO_RE.match(stripped):
        return {**line, "kind": "memo", **extra, "print": False, "text": unescape(stripped.strip("*[]"))}
    note = NOTE_RE.match(stripped)
    if note:
        return {**line, "kind": "note", **extra, "text": unescape(note.group(1))}
    if FOOTER_RE.match(stripped):
        return {**line, "kind": "footer", "print": False, "text": stripped}
    if TABLE_SEP_RE.match(stripped):
        return {**line, "kind": "table_sep", "print": False, **extra}
    if TABLE_RE.match(stripped):
        cells = [unescape(cell).strip() for cell in stripped.strip("|").split("|")]
        return {**line, "kind": "table_row", **extra, "cells": cells, "text": " | ".join(cells)}
    choice = CHOICE_RE.match(stripped)
    if choice and choice.group("text"):
        return {**line, "kind": "choice", **extra, "marker": choice.group("marker"),
                "text": f"{choice.group('marker')}) {unescape(choice.group('text')).strip()}"
                if choice.group("marker").isdigit() else unescape(stripped)}
    result = {**line, "kind": "text", **extra, "text": unescape(stripped)}
    if stripped.startswith("**") and not anchor:
        result["review"] = "unclassified_bold"
        result["bold"] = True
    return result


def hide_trailing(body):
    """In a choice question, hide text lines after the last choice.

    In the source these lines are usually page footers, running exam titles, or the
    shared case text of the next question set. They stay in the IR for review.
    Images after the last choice stay printed and are flagged for review.
    """
    choices = [index for index, item in enumerate(body) if item["kind"] == "choice"]
    if len(choices) < 2:
        return 0
    hidden = 0
    for item in body[choices[-1] + 1:]:
        if item["kind"] == "image":
            # An image may belong to this question (moved past a page break) or to
            # the next set. Keep it printed and ask for review.
            item["review"] = "image_after_choices"
            continue
        if item.get("print", True) and item["kind"] in ("text", "note", "table_row", "heading"):
            item["print"] = False
            item["trailing"] = True
            item["review"] = "after_last_choice"
            hidden += 1
    return hidden


def split_stem(body):
    body = body.strip()
    match = NUMBER_LABEL_RE.match(body + " ")
    if match:
        return unescape(match.group("label").strip()), unescape(body[match.end():].strip()) if match.end() <= len(body) else ""
    return "", unescape(body)


def cut_blocks(lines, parent_ids):
    """Yield (qid, q_index, end_index) for each parent question line."""
    starts = []
    for index, raw in enumerate(lines):
        match = Q_RE.match(raw.rstrip())
        if match and match.group("id") in parent_ids:
            starts.append((index, match.group("id")))
    for number, (start, qid) in enumerate(starts):
        limit = starts[number + 1][0] if number + 1 < len(starts) else len(lines)
        last_sub = start
        for index in range(start + 1, limit):
            anchor = ANCHOR_RE.search(lines[index].rstrip())
            if anchor and anchor.group("id").startswith(qid + "-"):
                last_sub = index
        end = limit
        for index in range(last_sub + 1, limit):
            text = lines[index].rstrip()
            anchor = ANCHOR_RE.search(text)
            if HEADING_RE.match(text) or (anchor and not anchor.group("id").startswith(qid + "-")):
                end = index
                break
        yield qid, start, end


def heading_paths(lines):
    """Map each line index to the latest heading text at levels 1-4 before it."""
    current, result = {}, []
    for raw in lines:
        result.append(dict(current))
        match = HEADING_RE.match(raw.rstrip())
        if match:
            level = len(match.group("level"))
            current = {k: v for k, v in current.items() if k < level}
            current[level] = unescape(match.group("text")).strip()
    return result


def exam_meta_map(lines):
    """Return (per-line exam meta, list of headings that carry a meta line).

    A meta line belongs to the nearest heading above it. It applies to the lines under
    that heading and under its sub-headings, until a heading of the same or a higher
    level. Inner meta keys override outer ones.
    """
    owner = {}
    heading_index = None
    for index, raw in enumerate(lines):
        text = raw.rstrip()
        if HEADING_RE.match(text):
            heading_index = index
            continue
        match = EXAM_META_RE.match(text)
        if match and heading_index is not None:
            owner.setdefault(heading_index, {}).update(parse_exam_meta(match.group("body")))
    stack, metas, found = [], [], []
    for index, raw in enumerate(lines):
        match = HEADING_RE.match(raw.rstrip())
        if match:
            level = len(match.group("level"))
            stack = [entry for entry in stack if entry[0] < level]
            stack.append((level, unescape(match.group("text")).strip(), owner.get(index, {})))
            if index in owner:
                found.append({"heading": stack[-1][1], "line": index + 1, "meta": owner[index]})
        merged = {}
        for _, _, meta in stack:
            merged.update(meta)
        metas.append(merged)
    return metas, found


def gap_summary(lines, blocks):
    """Count non-blank lines that are outside every question block."""
    inside = set()
    for _, start, end in blocks:
        inside.update(range(start, end))
    kinds = collections.Counter()
    meta = []
    for index, raw in enumerate(lines):
        if index in inside or not raw.strip():
            continue
        text = raw.rstrip()
        if HEADING_RE.match(text):
            kinds["heading"] += 1
        elif META_RE.match(text):
            kinds["meta"] += 1
            meta.append({"line": index + 1, "text": unescape(text).strip()})
        else:
            kinds["other"] += 1
    return {"counts": dict(kinds), "meta_lines": meta}


def ingest(csv_path, rawmd_paths, images_dir=None, overrides=None):
    with open(csv_path, encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))
    by_file = collections.defaultdict(dict)
    unlinked = []
    for order, row in enumerate(rows):
        link = LINK_RE.search(row.get("markdown", ""))
        if not link:
            unlinked.append(row.get("id"))
            continue
        by_file[link.group("file").strip()][row["id"]] = (order, row)
    questions, sources, missing, exam_meta = [], [], [], []
    rawmds = {Path(p).stem: Path(p) for p in rawmd_paths}
    for stem, wanted in by_file.items():
        path = rawmds.get(stem)
        if path is None:
            missing.extend(wanted)
            continue
        lines = path.read_text(encoding="utf-8").split("\n")
        blocks = list(cut_blocks(lines, set(wanted)))
        paths = heading_paths(lines)
        metas, meta_found = exam_meta_map(lines)
        exam_meta.extend({"rawmd": path.name, **item} for item in meta_found)
        found = set()
        for qid, start, end in blocks:
            if qid in found:
                raise SystemExit(f"Duplicate question anchor {qid} in {path.name}")
            found.add(qid)
            order, row = wanted[qid]
            match = Q_RE.match(lines[start].rstrip())
            label, stem_text = split_stem(match.group("body"))
            body = [classify(raw, qid) for raw in lines[start + 1:end]]
            while body and body[-1]["kind"] == "blank":
                body.pop()
            flags = []
            if hide_trailing(body):
                flags.append("trailing_hidden")
            if not stem_text:
                for item in body:
                    if item["kind"] == "text" and item.get("print", True):
                        stem_text = item["text"]
                        item["print"] = False
                        item["promoted_to_stem"] = True
                        flags.append("stem_promoted")
                        break
                else:
                    flags.append("empty_stem")
            q = {
                "id": qid, "order": order, "source": row.get("source", ""),
                "rawmd": path.name, "line": start + 1, "line_end": end,
                "page": row.get("page", ""), "pages": row.get("pages", ""),
                "source_no": row.get("source_no", ""), "type": row.get("type", ""),
                "year_raw": row.get("year_raw", ""), "year": year_label(row.get("year_raw")),
                "round_raw": row.get("round_raw", ""), "exam_date_raw": row.get("exam_date_raw", ""),
                "professor_raw": row.get("professor_raw", ""), "status": row.get("status", ""),
                "answer_status": row.get("answer_status", ""),
                "heading_path": [paths[start][level] for level in sorted(paths[start])],
                "number_label": label, "stem": stem_text, "lines": body, "flags": flags,
            }
            if metas[start]:
                q["exam_meta"] = dict(metas[start])
            professors = sorted({item["professor"] for item in body if item.get("professor")})
            if professors:
                q["professor_lines"] = professors
            questions.append(q)
        sources.append({"rawmd": path.name, "sha256": sha256(path), "question_lines": len(blocks),
                        "csv_rows": len(wanted), "outside_blocks": gap_summary(lines, blocks)})
        missing.extend(sorted(set(wanted) - found))
    questions.sort(key=lambda q: q["order"])
    year_review = assign_year_labels(questions)
    applied = apply_overrides(questions, overrides or {})
    images = check_images(questions, images_dir)
    return {"schema": IR_SCHEMA, "csv": {"file": Path(csv_path).name, "sha256": sha256(csv_path),
                                         "rows": len(rows), "unlinked": unlinked},
            "sources": sources, "images_dir_name": Path(images_dir).name if images_dir else None,
            "images": images, "overrides_applied": applied,
            "missing_blocks": missing, "exam_meta": exam_meta, "year_review": year_review,
            "questions": questions}


def apply_overrides(questions, overrides):
    by_id = {q["id"]: q for q in questions}
    applied = []
    for qid, change in overrides.items():
        q = by_id.get(qid)
        if q is None:
            applied.append({"id": qid, "error": "unknown id"})
            continue
        for key, value in (("print", True), ("hide", False)):
            for index in change.get(key, []):
                if 0 <= index < len(q["lines"]):
                    q["lines"][index]["print"] = value
                    q["lines"][index]["override"] = key
                    applied.append({"id": qid, "line": index, "set": key})
                else:
                    applied.append({"id": qid, "line": index, "error": "index out of range"})
    return applied


def check_images(questions, images_dir):
    names = [image["file"] for q in questions for item in q["lines"] if item["kind"] == "image"
             for image in item["images"]]
    if not images_dir:
        return {"referenced": len(names), "checked": False}
    root = Path(images_dir)
    missing = sorted({name for name in names if not (root / name).is_file()})
    return {"referenced": len(names), "unique": len(set(names)), "checked": True, "missing": missing}


def summary(ir):
    kinds = collections.Counter(item["kind"] for q in ir["questions"] for item in q["lines"])
    answers = collections.Counter(re.sub(r"\d+", "N", item.get("label", ""))
                                  for q in ir["questions"] for item in q["lines"] if item["kind"] == "answer")
    review = [{"id": q["id"], "line": index, "kind": item["kind"], "reason": item.get("review", item["kind"]),
               "print": item.get("print", True), "text": item.get("text", "")[:80]}
              for q in ir["questions"] for index, item in enumerate(q["lines"])
              if (item.get("review") or item["kind"] == "correction") and "override" not in item]
    return {"questions": len(ir["questions"]), "csv_rows": ir["csv"]["rows"],
            "per_source": {s["rawmd"]: s["question_lines"] for s in ir["sources"]},
            "missing_blocks": len(ir["missing_blocks"]), "unlinked_rows": len(ir["csv"]["unlinked"]),
            "subquestions": kinds.get("subq", 0), "choices": kinds.get("choice", 0),
            "line_kinds": dict(kinds), "answer_labels": dict(answers.most_common()),
            "flags": dict(collections.Counter(f for q in ir["questions"] for f in q["flags"])),
            "years": dict(collections.Counter(q["year"] for q in ir["questions"]).most_common()),
            "exam_meta": ir.get("exam_meta", []),
            "year_review": ir.get("year_review", []),
            "images": ir["images"], "overrides": ir["overrides_applied"],
            "review_count": len(review), "review": review}


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")  # Korean JSON on cp949 consoles
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--csv", required=True)
    parser.add_argument("--rawmd", action="append", required=True)
    parser.add_argument("--images")
    parser.add_argument("--overrides")
    parser.add_argument("--out", required=True)
    parser.add_argument("--report", help="summary JSON path (default: <out>.report.json)")
    args = parser.parse_args()
    overrides = json.loads(Path(args.overrides).read_text(encoding="utf-8")) if args.overrides else None
    ir = ingest(args.csv, args.rawmd, args.images, overrides)
    Path(args.out).write_text(json.dumps(ir, ensure_ascii=False, indent=1), encoding="utf-8")
    report = summary(ir)
    report_path = Path(args.report or Path(args.out).with_suffix(".report.json"))
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    brief = {k: v for k, v in report.items() if k != "review"}
    print(json.dumps(brief, ensure_ascii=False, indent=2))
    ok = (not ir["missing_blocks"] and not ir["csv"]["unlinked"] and not ir["images"].get("missing")
          and not any("error" in entry for entry in ir["overrides_applied"]))
    raise SystemExit(0 if ok else 1)


if __name__ == "__main__":
    main()
