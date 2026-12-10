"""Shared helpers for the question IR (`yama-ir/1`).

The IR is produced by ingest.py from a question CSV and one or more rawmd files.
Other scripts (lookup, merge_questions, build_docx, validate) read the IR through
these helpers so that year labels, tags, history lines and printable lines are
computed in one place.
"""
import json
import re
import unicodedata
from pathlib import Path

IR_SCHEMA = "yama-ir/1"
FORMAT_REVISION = "yama-print/1.4.4"

# A question line: **Q. <label and stem>** ^<id>
Q_RE = re.compile(r"^\*\*Q\.\s*(?P<body>.*?)\s*\*\*\s*\^(?P<id>[A-Za-z0-9][\w-]*)\s*$")
ANCHOR_RE = re.compile(r"\s\^(?P<id>[A-Za-z0-9][\w-]*)\s*$")
HEADING_RE = re.compile(r"^(?P<level>#{1,6})\s+(?P<text>.*)$")
IMG_RE = re.compile(r"!\[\[([^\]|]+?)(?:\|(\d+))?\]\]")
NOTE_RE = re.compile(r"^\*\[(.+)\]\*$")
# Maker memos and source marks in note form ("*[제작자 메모: ...]*", "*[원본 표시: ...]*").
# They can name the answer, so they are never printed (kind "memo"), wherever they are.
MEMO_RE = re.compile(r"^\*\[\s*(?:제작자\s*메모|원본\s*표시|원문\s*표시)\s*[:：]")
CHOICE_RE = re.compile(r"^(?P<marker>\d{1,2}|[①②③④⑤⑥⑦⑧⑨⑩])(?:\\?\)|(?<=[①②③④⑤⑥⑦⑧⑨⑩]))\s*(?P<text>.*)$")
TABLE_RE = re.compile(r"^\|.*\|\s*$")
TABLE_SEP_RE = re.compile(r"^\|(?:\s*:?-{2,}:?\s*\|)+\s*$")
BOLD_LABEL_RE = re.compile(r"^\*\*(?P<label>[^*]{1,80}?)\*\*")
# Answer, mark and score labels. Lines with an anchor are never matched.
ANSWER_WORD_RE = re.compile(r"답|채점|배점|수기|표시")
NOT_ANSWER_RE = re.compile(r"답가지|시오|선택형|문항당")
REVIEW_WORD_RE = re.compile(r"정정|메모|주석")
# A plain (not bold) "label: value" line is an answer line only with a stricter word set.
# "표시" alone is excluded here because image notes such as "그림 표시: L" use it.
PLAIN_LABEL_RE = re.compile(r"^(?P<label>[^:：]{1,24})[:：]")
PLAIN_ANSWER_WORD_RE = re.compile(r"답|채점|배점|수기")
FOOTER_RE = re.compile(r"^-\s*\d{1,3}\s*-$")
# Source answer marks and highlight notes ("원문 표시(파란색): 3)", "원문 표시 — ...",
# "인쇄 답안 (p500) — 4"). They can name the answer, so they are never printed.
SOURCE_MARK_RE = re.compile(r"^\s*(?:>\s*)*(?:\*\*)?\s*(?:(?:원문|원본)\s*표시|인쇄\s*답안)")
META_RE = re.compile(r"^\s*(?:시험일|출제자)\s*[:：]")
# Exam metadata confirmed by the user, written under the exam header (INPUT_SPEC §4.1):
#   > 시험메타: 시행=단일; 확인일=2026-01-31; 사유=...
EXAM_META_RE = re.compile(r"^\s*>\s*시험메타\s*[:：]\s*(?P<body>.*)$")
YEAR_REVIEW_OPTIONS = ["하나의 시험으로 묶기", "시점별로 (1)(2) 나누기", "기타"]
PROFESSOR_RE = re.compile(r"출제자\s*[:：]\s*([^\s/,]+)")
MD_ESCAPE_RE = re.compile(r"\\([\\`*_{}\[\]()#+\-.!|>~])")
# A leading question number inside the Q line, for example "1.", "106-1.", "2)",
# "증례1.", "문제 2", "주관식 3", "2번.", "4~5." (shared stem range), "무번호.".
# Digits need a following "." or ")".
NUMBER_LABEL_RE = re.compile(
    r"^(?P<label>(?:\d+(?:-\d+)?(?:\s*\\?~\s*\d+(?:-\d+)?)?\s*[.)]|(?:증례|문제|주관식)\s*\d*\s*[.:)]?"
    r"|무번호\s*[.:)]?|\d+번\s*[.:)]?|[a-h]\s*[.)]))\s+")


def unescape(text):
    """Remove Markdown escapes and bold markers for printing."""
    text = MD_ESCAPE_RE.sub(r"\1", text)
    return text.replace("**", "").rstrip()


YEAR_RAW_RE = re.compile(r"^(?:19|20)?(\d{2})(?:년도|년)?(?:-(\d))?$")
DATE_RE = re.compile(r"(20\d{2})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})")


def year_parts(year_raw):
    """Return (two-digit year, YYYY-K suffix or None). ('2023-2' -> ('23', 2)). Unknown -> (None, None)."""
    match = YEAR_RAW_RE.match((year_raw or "").strip())
    if not match:
        return None, None
    return match.group(1), int(match.group(2)) if match.group(2) else None


def year_label(year_raw):
    """Return the base year label without the sitting number: '2023-2' -> '23', '2015년도' -> '15'.
    The printed label with '(1)'/'(2)' comes from assign_year_labels()."""
    base, _ = year_parts(year_raw)
    return base or "연도미상"


def exam_date(text):
    """Return 'YYYY-MM-DD' from an exam date text, or '' when it has no full date."""
    match = DATE_RE.search(text or "")
    if not match:
        return ""
    return f"{match.group(1)}-{int(match.group(2)):02d}-{int(match.group(3)):02d}"


def exam_round(text):
    match = re.search(r"(\d+)\s*차", text or "")
    return f"{match.group(1)}차" if match else (text or "").strip()


def cover_round(text):
    """The round that counts for the cover scope (WORD_FORMAT §2): 'N차' for a numbered round,
    '추가시험' for a supplementary exam, else ''. Type values such as 'MEQ2' are not rounds."""
    match = re.search(r"(\d+)\s*차", text or "")
    if match:
        return f"{match.group(1)}차"
    return "추가시험" if "추가" in (text or "") else ""


def exam_category(question_type):
    return "MEQ" if (question_type or "").upper().startswith("MEQ") else "MCQ"


def parse_exam_meta(body):
    """'시행=단일; 확인일=2026-01-31' -> {'시행': '단일', '확인일': '2026-01-31'}."""
    meta = {}
    for part in body.split(";"):
        key, sep, value = part.partition("=")
        if sep and key.strip():
            meta[key.strip()] = value.strip()
    return meta


def meta_label(q, base):
    """Return the label fixed by the exam metadata, '' when the metadata has no sitting,
    or None when the value is not understood."""
    value = (q.get("exam_meta") or {}).get("시행", "").strip()
    if not value:
        return ""
    if value == "단일":
        return base
    match = re.fullmatch(r"\(?(\d+)\)?", value)
    return f"{base}({match.group(1)})" if match else None


def assign_year_labels(questions):
    """Set q['year'] to a proposed printed year label and return the review list.

    This is a default proposal, not a rule. The goal (WORD_FORMAT §3.2): one exam held at
    two sittings in one year prints '23(1)', '23(2)' from early to late; one sitting prints
    '23'. One exam = (year, round, category). The user-confirmed exam metadata line
    (q['exam_meta']) wins: '시행=단일' prints the plain year, '시행=(k)' prints 'YY(k)'. A
    '(k)' row still counts as a sitting of its exam, so the other sittings get numbers too.
    Without metadata, a sitting is the YYYY-K suffix of year_raw (no suffix = 1) or the exam
    date. Unclear cases (date-only split, label collision, conflicting metadata) go to the
    review list for the user. Every review entry has the user options YEAR_REVIEW_OPTIONS.
    """
    groups = {}
    review = []
    bad_meta = {}
    fixed_rows = {}
    for q in questions:
        base, suffix = year_parts(q.get("year_raw"))
        q["year"] = base or "연도미상"
        fixed = meta_label(q, base) if base else ""
        if fixed is None:
            bad_meta.setdefault((q.get("rawmd", ""), tuple(q.get("heading_path", []))), []).append(q)
        if not base:
            continue
        key = (base, exam_round(q.get("round_raw")), exam_category(q.get("type")))
        if fixed:
            q["year"] = fixed
            fixed_rows.setdefault(key, []).append(q)
            if fixed == base:
                continue  # 시행=단일: the plain label, no sitting number
            suffix = year_sitting(fixed)  # 시행=(k): counts as sitting k of this exam
        groups.setdefault(key, []).append((q, suffix, exam_date(q.get("exam_date_raw"))))
    for (rawmd, path), rows in bad_meta.items():
        review.append({"exam": " > ".join(path), "status": "check", "headings": exam_headings(rows),
                       "sittings": [], "options": YEAR_REVIEW_OPTIONS,
                       "notes": [f"exam meta 시행={rows[0]['exam_meta'].get('시행')!r} is not 단일 or (k); ignored"]})
    for (base, round_text, category), rows in groups.items():
        suffix_dates = {}
        for _, suffix, date in rows:
            if suffix is not None and date:
                suffix_dates.setdefault(date, set()).add(suffix)
        sittings = {}
        undated = []
        for q, suffix, date in rows:
            if suffix is None and date and len(suffix_dates.get(date, ())) == 1:
                suffix = next(iter(suffix_dates[date]))
            if suffix is not None:
                sittings.setdefault(("K", suffix), []).append((q, date))
            elif date:
                sittings.setdefault(("D", date), []).append((q, date))
            else:
                undated.append(q)
        plain_dates = sorted(key for key in sittings if key[0] == "D")
        notes = []
        if undated:
            if len(plain_dates) > 1:
                notes.append("undated rows next to several dated sittings; joined the earliest")
                target = plain_dates[0]
            elif plain_dates:
                target = plain_dates[0]
            else:
                target = ("K", 1)
            sittings.setdefault(target, []).extend((q, "") for q in undated)
        provisional = len(plain_dates) > 1 or (plain_dates and ("K", 1) in sittings)
        if provisional:
            notes.append("provisional: sittings split by exam date only (no YYYY-K suffix, no user "
                         "confirmation); ask the user")

        def first_date(key):
            dates = sorted(date for _, date in sittings[key] if date)
            return dates[0] if dates else ""

        def order(key):
            return (1 if key[0] == "D" else key[1], first_date(key) if key[0] == "D" else "")

        ordered = sorted(sittings, key=order)
        dated = [first_date(key) for key in ordered]
        if all(dated) and dated != sorted(dated):
            notes.append("suffix order differs from exam date order")
        fixed_here = fixed_rows.get((base, round_text, category), [])
        fixed_ids = {id(q) for q in fixed_here}
        numbered = {q["year"] for q in fixed_here if q["year"] != base}
        for index, key in enumerate(ordered, 1):
            label = base if len(ordered) == 1 else f"{base}({index})"
            auto = [q for q, _ in sittings[key] if id(q) not in fixed_ids]
            metas = {q["year"] for q, _ in sittings[key] if id(q) in fixed_ids}
            if auto and metas and metas != {label}:
                notes.append(f"sitting {key[0]}:{key[1]}: exam meta says {sorted(metas)}, other rows get {label}")
            elif auto and not metas and label in numbered:
                notes.append(f"label {label} is fixed by exam meta for other rows; rows of {key[0]}:{key[1]} collide")
            for q in auto:
                q["year"] = label
        if any(q["year"] == base for q in fixed_here) and len(ordered) > 1:
            notes.append("exam meta says 시행=단일 for some rows, but other rows of this exam have several sittings")
        if notes:
            review.append({"exam": f"{base} {round_text or '(차수 없음)'} {category}",
                           "status": "provisional" if provisional else "check",
                           "headings": exam_headings(q for q, _, _ in rows),
                           "sittings": [{"label": f"{base}({i})" if len(ordered) > 1 else base,
                                         "key": f"{key[0]}:{key[1]}", "date": first_date(key),
                                         "questions": len(sittings[key])} for i, key in enumerate(ordered, 1)],
                           "options": YEAR_REVIEW_OPTIONS, "notes": notes})
    multi = {year_parts(q.get("year_raw"))[0] for q in questions if "(" in q["year"]}
    for (base, round_text, category), rows in groups.items():
        if base in multi and not round_text and all("(" not in q["year"] for q, _, _ in rows):
            review.append({"exam": f"{base} (차수 없음) {category}", "status": "check",
                           "headings": exam_headings(q for q, _, _ in rows),
                           "sittings": [{"label": base, "questions": len(rows)}], "options": YEAR_REVIEW_OPTIONS,
                           "notes": ["no round; other exams of this year have sittings, so the plain label may hide one"]})
    return review


def exam_headings(questions):
    """The heading paths that hold the questions, with question counts, in first-seen order.
    The exam meta line goes under the heading that covers all of them (INPUT_SPEC §4.1)."""
    seen = {}
    for q in questions:
        key = (q.get("rawmd", ""), tuple(q.get("heading_path", [])))
        seen[key] = seen.get(key, 0) + 1
    return [{"rawmd": rawmd, "heading_path": list(path), "questions": count}
            for (rawmd, path), count in seen.items()]


def year_key(label):
    """Return the tag year as an int (23 for '23(2)'), or None when unknown."""
    match = re.match(r"^(\d{2})", label or "")
    return int(match.group(1)) if match else None


def year_sitting(label):
    """Return the sitting number of a printed label ('23(2)' -> 2, '23' -> 0)."""
    match = re.search(r"\((\d+)\)$", label or "")
    return int(match.group(1)) if match else 0


def number_label(source_no):
    value = (source_no or "").strip()
    if not value:
        return "번호 미상"
    return f"{value}번" if value[-1].isdigit() else value


def sort_members(questions):
    """Latest year first ('23(2)' before '23(1)'). Within a year, keep source order."""
    def key(q):
        year = year_key(q["year"])
        if year is not None:
            year += 1900 if year >= 70 else 2000  # '99' (1999) is older than '23'
        return (-(year or -1), -year_sitting(q["year"]), q.get("order", 0))
    return sorted(questions, key=key)


def display_tag(questions):
    """Merged year tag, latest first: '[25,23(2),23(1)]'."""
    keys = []
    for q in sort_members(questions):
        if q["year"] not in keys:
            keys.append(q["year"])
    return "[" + ",".join(keys) + "]"


def history_line(questions):
    parts = []
    for q in sort_members(questions):
        year = q["year"]
        parts.append(f"{year}{'' if year == '연도미상' else '년'} {number_label(q.get('source_no'))}")
    return "※ 출제 이력: " + " · ".join(parts)


def printable_lines(q):
    """Lines that the Word body prints for one question, in order (after the stem)."""
    return [line for line in q["lines"] if line.get("print", True)]


# ---------------------------------------------------------------- choice order of merged members
# One rule for the builder (merge notice), validate (required notice) and merge_questions (kind).
ORDER_MARK_RE = re.compile(r"^\s*[-*]?\s*(?:\d{1,2}\s*\\?[).]|[①-⑩])\s*")
ORDER_BODY_KINDS = ("text", "subq", "table_row", "note")
ORDER_CHOICE_MATCH = 0.6


def loose_text(text):
    """NFKC, casefold, no tags, no spaces, no punctuation, no symbols."""
    text = unicodedata.normalize("NFKC", text or "").casefold()
    return re.sub(r"[\W_]+", "", re.sub(r"<[^>]+>", "", text))


def ordered_choices(q):
    """Normalized printed choices in order: choice lines and text lines with a choice mark."""
    found = [loose_text(ORDER_MARK_RE.sub("", line.get("text", ""), count=1)) for line in printable_lines(q)
             if line["kind"] == "choice"
             or (line["kind"] in ORDER_BODY_KINDS and ORDER_MARK_RE.match(line.get("text", "")))]
    return [text for text in found if text]


def _bigrams(text):
    return {text[i:i + 2] for i in range(len(text) - 1)} or ({text} if text else set())


def _dice(a, b):
    a, b = _bigrams(a), _bigrams(b)
    return 2 * len(a & b) / (len(a) + len(b)) if a and b else 0.0


def choice_positions(representative, other):
    """Pair each choice of `other` with one choice of `representative` and return the
    representative positions in the order of `other`. Pairing: equal text first, then the
    highest bigram similarity (at least ORDER_CHOICE_MATCH), then the remaining choices in order."""
    scored = sorted(((1.0 if a == b else _dice(a, b), i, j) for i, a in enumerate(representative)
                     for j, b in enumerate(other)), key=lambda s: (-s[0], s[1], s[2]))
    mapping, used = {}, set()
    for score, i, j in scored:
        if score >= ORDER_CHOICE_MATCH and i not in used and j not in mapping:
            mapping[j] = i
            used.add(i)
    rest = [i for i in range(len(representative)) if i not in used]
    for j, i in zip([j for j in range(len(other)) if j not in mapping], rest):
        mapping[j] = i
    return [mapping[j] for j in sorted(mapping)]


def choice_order_differs(members):
    """True when a member prints its choices in another order than the representative
    (members[0], the latest member). A choice notice is needed exactly then (WORD_FORMAT §4)."""
    representative = ordered_choices(members[0])
    for q in members[1:]:
        positions = choice_positions(representative, ordered_choices(q))
        if positions != sorted(positions):
            return True
    return False


def load_ir(path):
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    if data.get("schema") != IR_SCHEMA:
        raise SystemExit(f"Not a {IR_SCHEMA} file: {path}")
    return data


def index_ir(data):
    return {q["id"]: q for q in data["questions"]}
