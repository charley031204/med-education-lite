"""Write the user-confirmed exam metadata line into a source rawmd (INPUT_SPEC §4.1).

The line goes under an exam header, at the end of the header quote block
(after `> 원문 표제:` / `> 시험일:`), or right under the header when it has no quote block:

    ## 2023 과목 1차 MEQ

    > 원문 표제: ...
    > 시험메타: 시행=단일; 확인일=2026-01-31; 사유=사용자 확인: 한 시험

Keys: 시행 (단일, (1), (2), ...), 확인일 (YYYY-MM-DD), 사유 (one line). One meta line per
header. The script adds or updates only that line (and one blank line when the header has
no quote block). It changes nothing else. Written lines use the dominant line ending of
the file (LF or CRLF).

Steps of `set`: copy the rawmd to --backup-dir (a folder that is not the rawmd folder),
write the line, then check that the question lines, the block anchors and every other
line are unchanged (and the CSV hash with --csv). On a failed check it restores the backup.
An existing key with a different value is replaced only with --force (after the user
confirms the new value).

Usage:
    python exam_meta.py list --rawmd a.md
    python exam_meta.py set --rawmd a.md --heading "<exact heading text>" [--line N]
        --set 시행=단일 --set 사유="..." [--set 확인일=YYYY-MM-DD] --backup-dir <folder>
        [--csv questions.csv] [--force]
"""
import argparse
import datetime
import difflib
import hashlib
import json
import re
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from yama_ir import ANCHOR_RE, EXAM_META_RE, HEADING_RE, Q_RE, parse_exam_meta, unescape  # noqa: E402

KEY_ORDER = ["시행", "확인일", "사유"]


def read_lines(path):
    data = Path(path).read_bytes()
    bom = data.startswith(b"\xef\xbb\xbf")
    text = data[3:].decode("utf-8") if bom else data.decode("utf-8")
    return text.split("\n"), bom


def write_lines(path, lines, bom):
    data = "\n".join(lines).encode("utf-8")
    Path(path).write_bytes((b"\xef\xbb\xbf" if bom else b"") + data)


def headings(lines):
    return [(index, len(m.group("level")), unescape(m.group("text")).strip())
            for index, m in ((i, HEADING_RE.match(raw.rstrip())) for i, raw in enumerate(lines)) if m]


def section_end(lines, start):
    for index in range(start + 1, len(lines)):
        if HEADING_RE.match(lines[index].rstrip()) or Q_RE.match(lines[index].rstrip()):
            return index
    return len(lines)


def meta_lines(lines, heading_index):
    """Indexes of meta lines that belong to the header (before the next heading or question)."""
    return [index for index in range(heading_index + 1, section_end(lines, heading_index))
            if EXAM_META_RE.match(lines[index].rstrip())]


def fingerprint(lines):
    return {"question_lines": sum(bool(Q_RE.match(raw.rstrip())) for raw in lines),
            "anchors": [m.group("id") for m in (ANCHOR_RE.search(raw.rstrip()) for raw in lines) if m]}


def format_meta(meta):
    keys = [k for k in KEY_ORDER if k in meta] + [k for k in meta if k not in KEY_ORDER]
    return "> 시험메타: " + "; ".join(f"{k}={meta[k]}" for k in keys)


def normalize(key, value):
    value = value.strip()
    if any(ch in value for ch in ";\n\r"):
        raise SystemExit(f"{key}: the value must be one line without ';'")
    if key == "시행":
        match = re.fullmatch(r"\(?(\d+)\)?", value)
        if match:
            return f"({int(match.group(1))})"
        if value != "단일":
            raise SystemExit("시행 must be 단일 or (k)")
    if key == "확인일" and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", value):
        raise SystemExit("확인일 must be YYYY-MM-DD")
    return value


def find_heading(lines, text, line_no=None):
    found = [h for h in headings(lines) if h[2] == text.strip()]
    if line_no is not None:
        found = [h for h in found if h[0] + 1 == line_no]
    if len(found) != 1:
        raise SystemExit(f"heading {text!r}: {len(found)} matches (use the exact text and --line N)")
    return found[0][0]


def set_meta(rawmd, heading, values, backup_dir, line_no=None, csv_path=None, force=False, today=None):
    rawmd = Path(rawmd).resolve()
    backup_dir = Path(backup_dir).resolve()
    if backup_dir == rawmd.parent or rawmd.parent in backup_dir.parents:
        raise SystemExit("--backup-dir must be outside the rawmd folder")
    lines, bom = read_lines(rawmd)
    before = fingerprint(lines)
    csv_hash = hashlib.sha256(Path(csv_path).read_bytes()).hexdigest() if csv_path else None
    index = find_heading(lines, heading, line_no)
    existing = meta_lines(lines, index)
    if len(existing) > 1:
        raise SystemExit(f"header has {len(existing)} meta lines; keep one by hand first")
    meta = parse_exam_meta(EXAM_META_RE.match(lines[existing[0]].rstrip()).group("body")) if existing else {}
    new = dict(meta)
    conflicts = {}
    for key, value in values.items():
        value = normalize(key, value)
        if key in meta and meta[key] != value:
            conflicts[key] = {"old": meta[key], "new": value}
        new[key] = value
    if conflicts and not force:
        print(json.dumps({"status": "CONFLICT", "conflicts": conflicts}, ensure_ascii=False))
        raise SystemExit(2)
    if new != meta and "확인일" not in values:
        new["확인일"] = today or datetime.date.today().isoformat()
    if new == meta:
        return {"status": "UNCHANGED", "line": existing[0] + 1, "meta": meta}
    # Written lines take the dominant line ending of the file (lines keep "\r" on CRLF files).
    eol = "\r" if sum(raw.endswith("\r") for raw in lines[:-1]) * 2 > max(len(lines) - 1, 1) else ""
    text = format_meta(new) + eol
    out = list(lines)
    if existing:
        out[existing[0]] = text
        line = existing[0]
    else:
        pos = index + 1
        while pos < len(out) and not out[pos].strip():
            pos += 1
        if pos < len(out) and out[pos].lstrip().startswith(">"):
            while pos < len(out) and out[pos].lstrip().startswith(">"):
                pos += 1
            out[pos:pos] = [text]
            line = pos
        else:
            insert = [eol, text] + ([eol] if index + 1 < len(out) and out[index + 1].strip() else [])
            out[index + 1:index + 1] = insert
            line = index + 2
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    backup = backup_dir / f"{rawmd.name}.{stamp}.bak"
    shutil.copy2(rawmd, backup)
    write_lines(rawmd, out, bom)
    problems = verify(read_lines(rawmd)[0], lines, before, csv_path, csv_hash)
    if problems:
        shutil.copy2(backup, rawmd)
        print(json.dumps({"status": "RESTORED", "problems": problems, "backup": str(backup)}, ensure_ascii=False))
        raise SystemExit(1)
    return {"status": "WRITTEN", "line": line + 1, "meta": new, "previous": meta or None,
            "backup": str(backup), "question_lines": before["question_lines"], "anchors": len(before["anchors"])}


def verify(after, original, before, csv_path, csv_hash):
    problems = []
    if fingerprint(after) != before:
        problems.append("question lines or anchors changed")
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, original, after, autojunk=False).get_opcodes():
        if tag == "equal":
            continue
        changed = original[i1:i2] + after[j1:j2]
        if any(raw.strip() and not EXAM_META_RE.match(raw.rstrip()) for raw in changed):
            problems.append(f"a non-meta line changed near line {i1 + 1}")
    if csv_path and hashlib.sha256(Path(csv_path).read_bytes()).hexdigest() != csv_hash:
        problems.append("CSV changed")
    return problems


def list_meta(rawmd):
    lines, _ = read_lines(rawmd)
    result = []
    for index, level, text in headings(lines):
        for line in meta_lines(lines, index):
            result.append({"heading": text, "level": level, "heading_line": index + 1, "line": line + 1,
                           "meta": parse_exam_meta(EXAM_META_RE.match(lines[line].rstrip()).group("body"))})
    return result


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")  # Korean JSON on cp949 consoles
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    sub = parser.add_subparsers(dest="command", required=True)
    listing = sub.add_parser("list")
    listing.add_argument("--rawmd", required=True)
    setter = sub.add_parser("set")
    setter.add_argument("--rawmd", required=True)
    setter.add_argument("--heading", required=True)
    setter.add_argument("--line", type=int)
    setter.add_argument("--set", action="append", required=True, dest="values", metavar="KEY=VALUE")
    setter.add_argument("--backup-dir", required=True)
    setter.add_argument("--csv")
    setter.add_argument("--force", action="store_true")
    args = parser.parse_args()
    if args.command == "list":
        print(json.dumps(list_meta(args.rawmd), ensure_ascii=False, indent=1))
        return
    values = {}
    for item in args.values:
        key, sep, value = item.partition("=")
        if not sep or not key.strip():
            raise SystemExit(f"--set needs KEY=VALUE: {item!r}")
        values[key.strip()] = value
    result = set_meta(args.rawmd, args.heading, values, args.backup_dir, args.line, args.csv, args.force)
    print(json.dumps(result, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
