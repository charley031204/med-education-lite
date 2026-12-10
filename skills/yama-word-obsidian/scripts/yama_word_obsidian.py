"""Parse validated Yama Word files into the immutable question IR."""

import argparse
import copy
import hashlib
import importlib.util
import json
import os
import re
import shutil
import stat
import sys
import tempfile
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt
from docx.table import Table
from docx.text.paragraph import Paragraph


VALID_TYPES = ("객관식", "단답형", "보기형", "서술형", "매칭형")
OBJECTIVE_TYPES = ("객관식", "매칭형")
SUBJECTIVE_TYPES = ("단답형", "보기형", "서술형")
EXPLANATION_CALLOUT_TYPES = ("info", "example", "important")
ANSWER_CHILD_CALLOUT_TYPES = ("warning", "tip", *EXPLANATION_CALLOUT_TYPES, "cite")
MAX_ANSWER_LINE_LENGTH = 140
SHARED_STEM_LABEL = "공통지문"
STATEMENT_LABEL = "보기"
# 구형 야마 Word는 '가) … 나) …' 보기를 문두 문단 안에 이어 붙여 저장한다. 렌더러는 그 보기를
# 표시 단계에서만 떼어 중첩 [!quote] 보기 상자로 옮기고, 재파싱할 때 다시 한 줄로 잇는다.
# IR의 stem은 건드리지 않으므로 ir_sha256도, Word 왕복 결과도 달라지지 않는다.
STATEMENT_LABEL_ORDINALS = "가나다라마바사아자차카타파하"
STATEMENT_MARKER = re.compile(rf"(?:^|\s)([{STATEMENT_LABEL_ORDINALS}])[.)](?=\s)")
MIN_STEM_STATEMENTS = 2


class SkillInputError(ValueError):
    def __init__(
        self,
        message: str,
        code: str = "input",
        report_context: dict | None = None,
    ) -> None:
        super().__init__(message)
        self.code = code
        self.report_context = report_context or {}


# 통합 야마는 타 학교(건양대) 기출과, 원본에 연도 표기가 없는 문항(`연도미상`)을 같은 문서에
# 싣는다. 연도 토큰은 `25` · `건양대23` · `연도미상` 세 형태다.
_YEAR_ATOM = r"(?:건양대)?\d{1,2}|연도미상"
YEAR_PREFIX = re.compile(
    rf"^\[\s*((?:{_YEAR_ATOM})(?:\s*,\s*(?:{_YEAR_ATOM}))*)\s*\]\s*(.*)$"
)
YEAR_TOKEN = re.compile(r"((?:건양대)?\d{1,2}(?=년)|연도미상)(?:년)?")
# 건양대 연도는 -1000 오프셋 정수로 보관한다. 음수라서 year-desc 정렬 시 충남대 연도 뒤에 붙고,
# 같은 두 자리 연도라도 학교가 섞이지 않는다.
KY_OFFSET = -1000
# 연도 미상은 0으로 보관한다. 상류 `yama-chapter-word`가 쓰는 표현과 같은 값이며,
# year-desc 정렬에서 실연도 뒤·건양대 앞에 놓인다.
UNKNOWN_YEAR = 0
UNKNOWN_YEAR_LABEL = "연도미상"

# `--min-year`가 설정되면 최신 출제연도가 그 값보다 이른 문항은 해설 대상에서 제외한다.
# 문항 자체를 통째로 빼는 것이며, 남는 문항의 years 리스트는 절대 자르지 않는다.
# 예) 21,20,19 출제 문항은 --min-year 21에서 살아남고 헤더에 세 연도를 모두 표기한다.
# 프로세스 단위 전역이라 parse에는 영향이 없고 validate-answers·emit·qc가 같은 값을 공유한다.
MIN_YEAR: int | None = None


def _question_in_scope(question: dict) -> bool:
    """Return whether a question survives the active `--min-year` filter."""
    if MIN_YEAR is None:
        return True
    years = question.get("years") if isinstance(question, dict) else None
    if not isinstance(years, list) or not years:
        return False
    return max(years) >= MIN_YEAR


def _year_value(token: str) -> int:
    """'25' → 25, '건양대23' → -977, '연도미상' → 0."""
    token = token.strip()
    if token == UNKNOWN_YEAR_LABEL:
        return UNKNOWN_YEAR
    if token.startswith("건양대"):
        return int(token[3:]) + KY_OFFSET
    return int(token)


def _year_label(value: int) -> str:
    """25 → '25', -977 → '건양대23', 0 → '연도미상'."""
    if value == UNKNOWN_YEAR:
        return UNKNOWN_YEAR_LABEL
    return f"건양대{value - KY_OFFSET:02d}" if value < 0 else f"{value}"
TITLE = re.compile(r"^(.+?)\s+(\S+)\s+기출\s+야마$")
SUBTITLE = re.compile(r"^(.+?)\s*\((.+?)\s+교수님\)$")
# 첫 선지가 "보기 : 1) …"처럼 보기 라벨과 한 줄에 붙어 오는 복기가 실제로 있다. 라벨을
# 건너뛰고 마커를 잡지 않으면 그 선지만 통째로 인식에서 빠진다(문항 본문은 그대로 렌더된다).
CHOICE = re.compile(
    r"^\s*(?:보\s*기\s*[:：]\s*)?([①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳]|[가나다라마바사아자차카타파하]\)|\(\d{1,2}\)|\d{1,2}[.)])"
)
PAGE_SUFFIX = re.compile(r"\s*\(p\.(\d+(?:\s*(?:,|~)\s*\d+)*)\)\s*$")
AUTHOR_SUFFIX = re.compile(r"\s*\(출제:\s*([^)]+?)\)\s*$")
EDITORIAL_HEADING = re.compile(r"^\[\s*(정리자|복기자|편집자)\s*(comment|코멘트|註|주|note)\s*\]\s*$", re.IGNORECASE)
MERGE_NOTICE = re.compile(r"※.*선지\s*통합")
SOURCE_HISTORY = re.compile(r"^※\s*출제 이력:\s*(.+)$")
EDITOR_NOTE = re.compile(r"^\s*▸\s*(.*)$")
COMMENT_LINE_PREFIXES = ("**수업 주제**", "**시험 포인트**", "**자료 안내**")


def choice_marker(text: str) -> str | None:
    """Return the leading choice label when a text line has one."""
    match = CHOICE.match(text)
    return match.group(1) if match else None


def split_stem_statements(stem: str) -> tuple[str, list[str]]:
    """Split an inline Korean statement list out of a stem, for display only.

    Returns the leading question text and its `가) …` statements. Every statement is a
    slice of the same characters in source order, so rejoining them with single spaces
    restores the immutable stem. Returns the stem unchanged when it carries no list.
    """
    if not isinstance(stem, str) or not stem:
        return stem, []
    marks = [(match.start(1), match.group(1)) for match in STATEMENT_MARKER.finditer(stem)]
    if len(marks) < MIN_STEM_STATEMENTS:
        return stem, []
    # 보기는 '가'에서 시작해 한 글자씩 순서대로 이어져야 한다. 본문에 우연히 섞인 '가.' 하나를
    # 보기로 오인해 불변 문두를 쪼개는 일을 막는 장치이므로 완화하지 말 것.
    if [mark[1] for mark in marks] != list(STATEMENT_LABEL_ORDINALS[: len(marks)]):
        return stem, []
    head = stem[: marks[0][0]].strip()
    if not head:
        return stem, []
    statements = []
    for order, (start, _) in enumerate(marks):
        end = marks[order + 1][0] if order + 1 < len(marks) else len(stem)
        statement = stem[start:end].strip()
        if not statement:
            return stem, []
        statements.append(statement)
    return head, statements


def _fold_stem_statement(body_lines: list[str], text: str) -> None:
    """Rejoin one rendered 보기 line into the stem it was split from."""
    for position in range(len(body_lines) - 1, -1, -1):
        if body_lines[position].strip():
            body_lines[position] = f"{body_lines[position]} {text}".strip()
            return
    body_lines.append(text)


def guess_type(stem: str, body: list[dict]) -> tuple[str, bool]:
    """Infer only the question types that the source visibly identifies."""
    text = stem + " " + " ".join(
        item.get("text", "")
        for item in body
        if isinstance(item, dict) and item.get("kind") == "text"
    )
    if any(term in text for term in ("매칭", "연결하시오", "짝지")):
        # 매칭형은 객관식 계열이라 선지 마커 없이는 답안을 구성할 수 없다.
        # 선지가 미복기된 매칭 문두는 확정이 아니라 의미 검토 대상으로 넘긴다.
        has_markers = any(
            isinstance(item, dict)
            and item.get("kind") == "text"
            and choice_marker(item.get("text", ""))
            for item in body
        )
        return "매칭형", not has_markers
    if any(
        isinstance(item, dict)
        and item.get("kind") == "text"
        and choice_marker(item.get("text", ""))
        for item in body
    ):
        return "객관식", False
    if "보기" in text:
        return "보기형", False
    if any(term in text for term in ("단답", "한 단어", "용어를 쓰")):
        return "단답형", False
    if any(term in text for term in ("서술", "설명하시오", "논하시오")):
        return "서술형", False
    return "서술형", True


def write_json(path: Path, value: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def _sha256_bytes(value: bytes) -> str:
    return hashlib.sha256(value).hexdigest()


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    try:
        with Path(path).open("rb") as stream:
            for chunk in iter(lambda: stream.read(1024 * 1024), b""):
                digest.update(chunk)
    except OSError as error:
        raise SkillInputError(f"Cannot read file for digest: {path}") from error
    return digest.hexdigest()


def _canonical_json_bytes(value) -> bytes:
    try:
        return json.dumps(
            value,
            ensure_ascii=False,
            sort_keys=True,
            separators=(",", ":"),
        ).encode("utf-8")
    except (TypeError, ValueError) as error:
        raise SkillInputError("Value cannot be canonically serialized.", "invalid_structure") from error


def _object_digest(value) -> str:
    return _sha256_bytes(_canonical_json_bytes(value))


def canonical_ir_digest(ir: dict) -> str:
    """Digest canonical IR content while excluding its self-referential digest field."""
    if not isinstance(ir, dict):
        raise SkillInputError("Question IR must be an object.", "invalid_structure")
    payload = copy.deepcopy(ir)
    meta = payload.get("meta")
    if not isinstance(meta, dict):
        raise SkillInputError("Question IR metadata must be an object.", "invalid_structure")
    meta.pop("ir_sha256", None)
    return _object_digest(payload)


def _bind_ir_provenance(ir: dict, source_path: Path) -> dict:
    meta = ir.setdefault("meta", {})
    meta["source_docx"] = str(Path(source_path).resolve())
    meta["source_docx_sha256"] = _sha256_file(source_path)
    meta.pop("ir_sha256", None)
    meta["ir_sha256"] = canonical_ir_digest(ir)
    return ir


def verify_ir_provenance(ir: dict) -> None:
    """Reject a missing/changed source or an IR edited after its canonical binding."""
    if not isinstance(ir, dict) or not isinstance(ir.get("meta"), dict):
        raise SkillInputError("Question IR has no provenance metadata.", "provenance_missing")
    meta = ir["meta"]
    source_value = meta.get("source_docx")
    source_digest = meta.get("source_docx_sha256")
    ir_digest = meta.get("ir_sha256")
    if not all(isinstance(value, str) and value for value in (source_value, source_digest, ir_digest)):
        raise SkillInputError("Question IR provenance is incomplete.", "provenance_missing")
    source = Path(source_value)
    if not source.is_file():
        raise SkillInputError("The bound source DOCX no longer exists.", "source_missing")
    if _sha256_file(source) != source_digest:
        raise SkillInputError("The source DOCX digest has changed.", "source_digest_mismatch")
    if canonical_ir_digest(ir) != ir_digest:
        raise SkillInputError("The canonical question IR digest has changed.", "ir_digest_mismatch")


def final_question_type(question: dict, answer: dict) -> str:
    """Return the one validated question type used by every downstream phase."""
    candidate = answer.get("type") if question.get("type_uncertain") is True else question.get("type")
    if candidate not in VALID_TYPES:
        raise SkillInputError("Question final type must be one of VALID_TYPES.", "invalid_type")
    return candidate


def _is_nonempty(value) -> bool:
    return isinstance(value, str) and bool(value.strip())


def _has_line_break(value) -> bool:
    return isinstance(value, str) and ("\r" in value or "\n" in value)


def _table_cells(line: str) -> list[str]:
    stripped = line.strip()
    if not (stripped.startswith("|") and stripped.endswith("|")):
        return []
    return [cell.strip() for cell in stripped[1:-1].split("|")]


def _is_table_separator(line: str) -> bool:
    cells = _table_cells(line)
    return bool(cells) and all(re.fullmatch(r":?-{3,}:?", cell) for cell in cells)


def _answer_line_kind(line: str) -> str:
    stripped = line.strip()
    if _table_cells(stripped):
        return "table"
    if re.match(r"^(?:[-*+]\s+|[①②③④⑤⑥⑦⑧⑨⑩]|\d+[.)]\s+)", stripped):
        return "list"
    if "→" in stripped or "↔" in stripped:
        return "flow"
    return "prose"


def _validate_subjective_readability(lines: list[str], qid: str, issue) -> None:
    for index, line in enumerate(lines):
        if len(line) > MAX_ANSWER_LINE_LENGTH:
            issue(
                qid,
                "answer_line_length",
                f"essay_lines[{index}] exceeds {MAX_ANSWER_LINE_LENGTH} characters",
            )

    table_indexes = [index for index, line in enumerate(lines) if _table_cells(line)]
    if table_indexes:
        groups = []
        current = []
        for index in table_indexes:
            if current and index != current[-1] + 1:
                groups.append(current)
                current = []
            current.append(index)
        if current:
            groups.append(current)
        for group in groups:
            table_lines = [lines[index] for index in group]
            counts = [len(_table_cells(line)) for line in table_lines]
            if (
                len(table_lines) < 3
                or not _is_table_separator(table_lines[1])
                or len(set(counts)) != 1
            ):
                issue(qid, "answer_table", "subjective Markdown table is malformed")

    if len(lines) >= 3 and not any(
        _answer_line_kind(line) != "prose"
        or bool(re.match(r"^\*\*.+?\*\*\s*(?:—|:)", line.strip()))
        for line in lines
    ):
        issue(
            qid,
            "answer_readability",
            "three or more subjective lines require a table, list, flow, or bold lead label",
        )


def _valid_explanation_callouts(record: dict, qid: str, issue) -> list[dict]:
    callouts = record.get("explanation_callouts", [])
    if not isinstance(callouts, list):
        issue(qid, "explanation_callout_structure", "explanation_callouts must be a list")
        return []
    valid = []
    for index, callout in enumerate(callouts):
        if not isinstance(callout, dict):
            issue(qid, "explanation_callout_structure", f"explanation_callouts[{index}] must be an object")
            continue
        kind = callout.get("type")
        title = callout.get("title")
        body = callout.get("lines")
        if kind not in EXPLANATION_CALLOUT_TYPES:
            issue(qid, "explanation_callout_type", f"unsupported explanation callout type: {kind}")
        if _has_line_break(title):
            issue(qid, "multiline_field", f"explanation_callouts[{index}].title must be one line")
        title_valid = _is_nonempty(title) and not str(title).lstrip().startswith("[!")
        if not title_valid:
            issue(qid, "explanation_callout_structure", f"explanation_callouts[{index}] requires a safe title")
        if not isinstance(body, list) or not body:
            issue(qid, "explanation_callout_structure", f"explanation_callouts[{index}].lines must be nonempty")
            continue
        body_valid = True
        for line_index, line in enumerate(body):
            if not _is_nonempty(line) or str(line).lstrip().startswith("[!"):
                issue(qid, "explanation_callout_structure", f"explanation_callouts[{index}].lines[{line_index}] is invalid")
                body_valid = False
            if _has_line_break(line):
                issue(qid, "multiline_field", f"explanation_callouts[{index}].lines[{line_index}] must be one line")
                body_valid = False
            if isinstance(line, str) and len(line) > MAX_ANSWER_LINE_LENGTH:
                issue(qid, "answer_line_length", f"explanation_callouts[{index}].lines[{line_index}] is too long")
                body_valid = False
        if body_valid:
            _validate_subjective_readability(body, qid, issue)
        if kind in EXPLANATION_CALLOUT_TYPES and title_valid and body_valid:
            valid.append(callout)
    return valid


def _ir_questions(ir: dict, issue) -> dict[str, dict]:
    questions = {}
    sections = ir.get("sections")
    if not isinstance(sections, list):
        issue("document", "invalid_structure", "sections must be a list")
        return questions
    for section_index, section in enumerate(sections):
        if not isinstance(section, dict):
            issue("document", "invalid_structure", "section records must be objects")
            continue
        for field in ("topic", "current"):
            if _has_line_break(section.get(field)):
                issue(
                    "document",
                    "multiline_field",
                    f"sections[{section_index}].{field} must be one line",
                )
        section_questions = section.get("questions")
        if not isinstance(section_questions, list):
            issue("document", "invalid_structure", "questions must be a list")
            continue
        for question_index, question in enumerate(section_questions):
            if not isinstance(question, dict):
                issue("document", "invalid_structure", "question records must be objects")
                continue
            if not _is_nonempty(question.get("qid")):
                issue("document", "invalid_structure", "question qid must be a string")
                continue
            if not _question_in_scope(question):
                continue
            qid = question["qid"]
            if qid in questions:
                issue(qid, "duplicate_ir_qid", "question qid appears more than once in IR")
            for field in ("type", "stem", "source_history"):
                if _has_line_break(question.get(field)):
                    issue(qid, "multiline_field", f"{field} must be one line")
            if "source_history" in question and not _is_nonempty(question["source_history"]):
                issue(qid, "invalid_structure", "source_history must be nonempty text")
            body = question.get("body")
            if not isinstance(body, list):
                issue(qid, "invalid_structure", "question body must be a list")
                body = []
            for body_index, item in enumerate(body):
                if not isinstance(item, dict):
                    issue(qid, "invalid_structure", f"body[{body_index}] must be an object")
                    continue
                kind = item.get("kind")
                if kind not in ("text", "image"):
                    issue(qid, "invalid_structure", f"body[{body_index}] has unknown kind")
                    continue
                field = "text" if kind == "text" else "path"
                value = item.get(field)
                if _has_line_break(value):
                    issue(qid, "multiline_field", f"body[{body_index}].{field} must be one line")
                if not _is_nonempty(value):
                    issue(qid, "invalid_structure", f"body[{body_index}].{field} must be nonempty")
                    continue
                if kind == "image":
                    try:
                        _work_image_relative(value)
                    except SkillInputError as error:
                        issue(qid, "image_path", str(error))
            questions.setdefault(qid, question)
    return questions


def _choice_markers(question: dict, issue) -> set[str]:
    body = question.get("body")
    if not isinstance(body, list):
        issue(question["qid"], "invalid_structure", "question body must be a list")
        return set()
    markers = set()
    for item in body:
        if not isinstance(item, dict):
            continue
        if item.get("kind") != "text":
            continue
        if not isinstance(item.get("text"), str):
            continue
        marker = choice_marker(item["text"])
        if marker is not None:
            markers.add(marker)
    return markers


def _valid_evidence_records(record: dict, field: str, qid: str, issue) -> list[dict]:
    """Return only complete one-line evidence records while reporting every malformed entry."""
    records = record.get(field)
    if not isinstance(records, list):
        issue(qid, "invalid_evidence", f"{field} must be a list")
        return []

    valid = []
    for index, evidence in enumerate(records):
        if not isinstance(evidence, dict):
            issue(qid, "invalid_evidence", f"{field}[{index}] must be an object")
            continue
        malformed = False
        for key in ("location", "text"):
            value = evidence.get(key)
            if _has_line_break(value):
                issue(qid, "multiline_field", f"{field}[{index}].{key} must be one line")
                malformed = True
            if not _is_nonempty(value):
                malformed = True
        if malformed:
            issue(
                qid,
                "invalid_evidence",
                f"{field}[{index}] requires nonempty one-line location and text",
            )
            continue
        valid.append(evidence)
    return valid


def validate_answers(ir: dict, answers: dict) -> list[dict]:
    """Return [{qid, code, detail}] issues without mutating inputs."""
    issues = []

    def issue(qid: str, code: str, detail: str) -> None:
        issues.append({"qid": qid, "code": code, "detail": detail})

    if not isinstance(ir, dict):
        issue("document", "invalid_structure", "question IR must be an object")
        questions = {}
    else:
        questions = _ir_questions(ir, issue)
    comment_lines = answers.get("comment_lines") if isinstance(answers, dict) else None
    if (
        not isinstance(comment_lines, list)
        or not 3 <= len(comment_lines) <= 8
        or any(
            not _is_nonempty(line)
            or not line.startswith(COMMENT_LINE_PREFIXES)
            for line in comment_lines
        )
    ):
        issue("document", "comment_lines", "must contain 3–8 prefixed nonempty lines")
    if isinstance(comment_lines, list):
        for index, line in enumerate(comment_lines):
            if _has_line_break(line):
                issue("document", "multiline_field", f"comment_lines[{index}] must be one line")

    answer_records = answers.get("answers") if isinstance(answers, dict) else None
    if not isinstance(answer_records, list):
        issue("document", "invalid_structure", "answers must be a list")
        answer_records = []

    seen_qids = set()
    known_answers = set()
    for record in answer_records:
        if not isinstance(record, dict):
            issue("document", "invalid_structure", "answer records must be objects")
            continue

        qid = record.get("qid")
        issue_qid = qid if isinstance(qid, str) else "document"
        if not isinstance(qid, str):
            issue(issue_qid, "unknown_qid", "qid must identify an IR question")
            continue
        if qid in seen_qids:
            issue(qid, "duplicate_qid", "qid appears more than once")
        seen_qids.add(qid)
        question = questions.get(qid)
        if question is None:
            issue(qid, "unknown_qid", "qid does not exist in the question IR")
            continue
        known_answers.add(qid)

        for field in (
            "correct_text",
            "answer_overview",
            "warning",
            "limitation",
            "textbook_supplement",
            "textbook_source",
        ):
            if _has_line_break(record.get(field)):
                issue(qid, "multiline_field", f"{field} must be one line")
        correct = record.get("correct")
        if isinstance(correct, list):
            for index, value in enumerate(correct):
                if _has_line_break(value):
                    issue(qid, "multiline_field", f"correct[{index}] must be one line")
        answer_type = record.get("type")
        if _has_line_break(answer_type):
            issue(qid, "multiline_field", "type must be one line")
        if answer_type not in VALID_TYPES:
            issue(qid, "invalid_type", "type must be one of VALID_TYPES")
        if question.get("type_uncertain") is not True and answer_type != question.get("type"):
            issue(qid, "type_mismatch", "answer type must match the certain parsed question type")
        try:
            question_type = final_question_type(question, record)
        except SkillInputError:
            question_type = None

        coverage = record.get("coverage")
        if coverage not in ("complete", "partial", "conflict"):
            issue(qid, "invalid_coverage", "coverage must be complete, partial, or conflict")

        lecture_evidence = _valid_evidence_records(record, "lecture_evidence", qid, issue)
        transcript_evidence = _valid_evidence_records(record, "transcript_evidence", qid, issue)
        has_lecture = bool(lecture_evidence)
        has_transcript = bool(transcript_evidence)
        limitation = record.get("limitation")
        if not (has_lecture or has_transcript) and not (
            coverage == "partial" and _is_nonempty(limitation)
        ):
            issue(qid, "evidence_required", "lecture or transcript evidence is required")

        for field in ("standard_textbook_used", "uncertain"):
            if not isinstance(record.get(field), bool):
                issue(qid, "invalid_boolean", f"{field} must be a boolean")
        textbook_used = record.get("standard_textbook_used") is True
        if textbook_used:
            if coverage == "complete":
                issue(
                    qid,
                    "complete_cannot_use_textbook",
                    "complete coverage cannot use standard textbook material",
                )
            elif coverage != "partial":
                issue(
                    qid,
                    "textbook_requires_partial_coverage",
                    "standard textbook use requires partial coverage",
                )
            if not _is_nonempty(record.get("warning")):
                issue(qid, "textbook_warning_required", "textbook use requires a warning")
            if not all(
                _is_nonempty(record.get(field))
                for field in ("limitation", "textbook_supplement", "textbook_source")
            ):
                issue(
                    qid,
                    "textbook_details_required",
                    "textbook use requires limitation, supplement, and source",
                )

        if coverage == "conflict":
            if not (has_lecture and has_transcript):
                issue(
                    qid,
                    "conflict_evidence_required",
                    "conflict coverage requires lecture and transcript evidence",
                )
            if not _is_nonempty(record.get("warning")):
                issue(qid, "conflict_warning_required", "conflict coverage requires a warning")

        _valid_explanation_callouts(record, qid, issue)

        if question_type in OBJECTIVE_TYPES:
            expected_markers = _choice_markers(question, issue)
            correct = record.get("correct")
            valid_correct = []
            if not isinstance(correct, list):
                issue(qid, "invalid_structure", "correct must be a list")
            else:
                for index, marker in enumerate(correct):
                    if not isinstance(marker, str):
                        issue(qid, "invalid_structure", f"correct[{index}] must be a string")
                        continue
                    if _has_line_break(marker):
                        issue(qid, "multiline_field", f"correct[{index}] must be one line")
                        continue
                    if not marker:
                        issue(qid, "invalid_structure", f"correct[{index}] must be nonempty")
                        continue
                    valid_correct.append(marker)
            if not valid_correct or not _is_nonempty(record.get("correct_text")) or not _is_nonempty(
                record.get("answer_overview")
            ):
                issue(
                    qid,
                    "objective_fields_required",
                    "correct, correct_text, and answer_overview are required",
                )
            correct_set = set(valid_correct)
            if (
                len(valid_correct) != len(correct_set)
                or not correct_set.issubset(expected_markers)
            ):
                issue(
                    qid,
                    "correct_coverage",
                    "correct markers must be unique immutable choice markers",
                )

            choices = record.get("choices")
            if not isinstance(choices, list):
                issue(qid, "invalid_structure", "choices must be a list")
                choices = []
            marker_counts = {}
            malformed_choice = False
            o_markers = set()
            for choice in choices:
                if not isinstance(choice, dict):
                    issue(qid, "invalid_structure", "choice records must be objects")
                    malformed_choice = True
                    continue
                marker = choice.get("marker")
                if not isinstance(marker, str) or not marker:
                    issue(qid, "invalid_structure", "choice marker must be a nonempty string")
                    malformed_choice = True
                    continue
                marker_counts[marker] = marker_counts.get(marker, 0) + 1
                for field in ("marker", "verdict", "label", "explanation"):
                    if _has_line_break(choice.get(field)):
                        issue(qid, "multiline_field", f"choice.{field} must be one line")
                verdict = choice.get("verdict")
                if verdict not in ("O", "X"):
                    issue(qid, "choice_verdict", "choice verdict must be O or X")
                elif verdict == "O":
                    o_markers.add(marker)
                if not _is_nonempty(choice.get("label")) or not _is_nonempty(
                    choice.get("explanation")
                ):
                    issue(
                        qid,
                        "objective_fields_required",
                        "each choice requires a label and explanation",
                    )
            actual_markers = set(marker_counts)
            if (
                len(choices) != len(expected_markers)
                or malformed_choice
                or actual_markers != expected_markers
                or any(count != 1 for count in marker_counts.values())
            ):
                missing = sorted(expected_markers - actual_markers)
                extra = sorted(actual_markers - expected_markers)
                detail = ", ".join(
                    part
                    for part in (
                        f"missing marker {missing[0]}" if missing else "",
                        f"unknown marker {extra[0]}" if extra else "",
                        "duplicate marker"
                        if any(count != 1 for count in marker_counts.values())
                        else "",
                        "invalid choice marker" if malformed_choice else "",
                    )
                    if part
                )
                issue(qid, "choice_coverage", detail or "choice markers must match the IR")
            if correct_set != o_markers:
                issue(
                    qid,
                    "correct_verdict_mismatch",
                    "correct markers must equal the markers whose verdict is O",
                )

        if question_type in SUBJECTIVE_TYPES:
            essay_lines = record.get("essay_lines")
            valid_essay_lines = 0
            readable_lines = []
            if isinstance(essay_lines, list):
                for index, line in enumerate(essay_lines):
                    if not isinstance(line, str) or not line.strip():
                        issue(
                            qid,
                            "invalid_structure",
                            f"essay_lines[{index}] must be a nonempty string",
                        )
                    elif _has_line_break(line):
                        issue(qid, "multiline_field", f"essay_lines[{index}] must be one line")
                    else:
                        valid_essay_lines += 1
                        readable_lines.append(line)
            if not isinstance(essay_lines, list) or valid_essay_lines == 0:
                issue(qid, "subjective_answer_required", "essay_lines must be nonempty")
            elif valid_essay_lines == len(essay_lines):
                _validate_subjective_readability(readable_lines, qid, issue)

    for qid in questions:
        if qid not in known_answers:
            issue(qid, "missing_answer", "IR question has no answer record")
    return issues


def ordered_questions(section: dict, sort_mode: str) -> list[dict]:
    """Return one section's in-scope questions in the requested stable display order."""
    questions = [
        question
        for question in section.get("questions", [])
        if _question_in_scope(question)
    ]
    if sort_mode == "word":
        return sorted(questions, key=lambda question: question["word_order"])
    if sort_mode == "year-desc":
        return sorted(
            questions,
            key=lambda question: (
                -max(question.get("years") or [0]),
                question["word_order"],
            ),
        )
    raise SkillInputError(f"Unsupported sort mode: {sort_mode}")


def _shared_photo_module():
    name = "_yama_shared_photos"
    if name not in sys.modules:
        path = Path(__file__).resolve().parents[2] / "yama-chapter-word/scripts/shared_photos.py"
        spec = importlib.util.spec_from_file_location(name, path)
        module = importlib.util.module_from_spec(spec)
        sys.modules[name] = module
        spec.loader.exec_module(module)
    return sys.modules[name]


def _photo_word_module():
    scripts = Path(__file__).resolve().parents[2] / "yama-chapter-word/scripts"
    if str(scripts) not in sys.path:
        sys.path.insert(0, str(scripts))
    import yama_photo_word
    return yama_photo_word


def _verify_shared_sidecar(output_path, ir, sort_mode, *, expected_digest=None):
    path = Path(output_path).with_suffix(".shared-photos.json")
    _assert_no_reparse_path(path)
    bundle = _load_json_object(path)
    if (bundle.get("schema") != "yama-shared-photo-bank/1" or bundle.get("ir") != ir
            or bundle.get("sort_mode") != sort_mode or bundle.get("min_year") != MIN_YEAR
            or bundle.get("markdown_sha256") != _sha256_file(output_path)
            or (expected_digest is not None and _sha256_file(path) != expected_digest)):
        raise SkillInputError("Durable shared-photo manifest changed.", "grouping_drift")
    _shared_photo_context(ir, image_root=Path(output_path).parent)
    return {"path": str(path.resolve()), "sha256": _sha256_file(path)}


def _shared_photo_context(ir, *, image_root=None):
    """Read the Word-approved plan without changing source questions or answers."""
    stored = ir.get("meta", {}).get("shared_photos")
    if not stored:
        return None
    core = _shared_photo_module()
    root = Path(image_root or ir["meta"]["work_root"])
    aliases = stored["image_paths"]
    resolver = {original: root / relative for original, relative in aliases.items()}
    errors = core.validate_manifest(stored["manifest"], questions=stored["payload"]["questions"],
                                    image_root=resolver, require_complete=True)
    if errors:
        raise SkillInputError(f"Word photo review is invalid: {errors}", "photo_review_required")
    plan = core.grouping_plan(stored["manifest"])
    return {**stored, "plan": plan, "image_root": root}


def _require_photo_review(ir):
    if any(item.get("kind") == "image" for section in ir.get("sections", [])
           for q in section.get("questions", []) for item in q.get("body", [])):
        if not ir.get("meta", {}).get("shared_photos"):
            raise SkillInputError(
                "Photographs require the reviewed manifest embedded in a measured question-only Word. "
                "Inventory this legacy Word, rebuild and verify Word, then parse it again.",
                "photo_review_required")
        _shared_photo_context(ir)


def _photo_units(ir, sort_mode, context):
    parents = context["plan"]["parents"]
    by_qid = {qid: parent for parent in parents for qid in parent["question_ids"]}
    units = []
    for section in ir["sections"]:
        ordered = ordered_questions(section, sort_mode)
        selected = {q["qid"]: q for q in ordered}
        emitted = set()
        for q in ordered:
            if q["qid"] in emitted:
                continue
            parent = by_qid.get(q["qid"])
            members = [item for item in ordered if parent and item["qid"] in parent["question_ids"]] if parent else [q]
            if any(item["qid"] not in selected for item in members):
                raise SkillInputError("Photo group crosses section boundaries.", "grouping_drift")
            emitted.update(item["qid"] for item in members)
            units.append({"section": section, "parent": parent, "questions": members,
                          "grouped": len(members) > 1})
    return units


def _photo_memberships(context, q):
    plan_q = next((item for p in context["plan"]["parents"] for item in p["questions"]
                   if item["id"] == q["qid"]), None)
    images = [i for i, item in enumerate(q.get("body", [])) if item["kind"] == "image"]
    memberships = (plan_q or {}).get("image_memberships", [])
    if len(images) != len(memberships):
        raise SkillInputError(f"Photo occurrence count differs for {q['qid']}", "grouping_drift")
    return dict(zip(images, memberships))


def _unit_photos(unit):
    selected = {q["qid"] for q in unit["questions"]}
    images = (unit["parent"] or {}).get("images", [])
    return [{**item, "shared": len(set(item["question_ids"]) & selected) > 1}
            for item in images if set(item["question_ids"]) & selected]


def _validate_indication_grouping(context, indications, ir):
    if indications is None or context is None:
        return
    links = {}
    for section in ir["sections"]:
        for q in section["questions"]:
            for index, member in _photo_memberships(context, q).items():
                links.setdefault((q["qid"], q["body"][index]["path"]), set()).add(member["photo_id"])
    annotation_photo_ids = set()
    for group in indications["manifest"]["groups"]:
        found = set()
        for occurrence in indications["manifest"]["deduplication"]["occurrences"]:
            if occurrence.get("in_scope") and occurrence["group_id"] == group["group_id"]:
                found.update(links.get((occurrence["qid"], occurrence["source_image"]), set()))
        if len(found) != 1:
            raise SkillInputError("Indication grouping differs from the approved Word. Rebuild Word first.",
                                  "grouping_drift")
        if found & annotation_photo_ids:
            raise SkillInputError("Several annotation groups independently regroup one Word photograph.", "grouping_drift")
        annotation_photo_ids.update(found)
        canonical = next((p for p in context["plan"]["photos"] if p["id"] in found), None)
        if canonical is None or context["image_paths"][canonical["canonical_path"]] != group["source_image"]:
            raise SkillInputError("Indication canonical photograph differs from Word.", "grouping_drift")


def _nest_lines(lines):
    return ["> " + line if line else ">" for line in lines]


def _render_grouped_markdown(ir, answers, sort_mode, indications, context):
    _validate_indication_grouping(context, indications, ir)
    answer_by_qid = {a["qid"]: a for a in answers["answers"]}
    lines = ["> [!quote] 공지", "> 본 자료의 저작권은 **KAISTUDY**에 있습니다.", ">",
             "> > [!abstract] 정리 Comment", *[f"> > {line}" for line in answers["comment_lines"]]]
    current_section = None
    number = 0
    for unit in _photo_units(ir, sort_mode, context):
        heading = _section_heading(unit["section"])
        if unit["section"] is not current_section:
            lines.extend(["", heading])
            current_section = unit["section"]
        lines.extend(["", "---", ""])
        photos = _unit_photos(unit)
        labels = {p["photo_id"]: chr(65 + i) for i, p in enumerate(photos)}
        shared = {p["photo_id"] for p in photos if p["shared"] and unit["grouped"]}
        if unit["grouped"]:
            number += 1
            lines.extend([f"> [!question] [공통사진 문항] 묶음 {number}", ">"])
            for photo in photos:
                if photo["photo_id"] in shared:
                    path = context["image_paths"][photo["path"]]
                    lines.extend([f"> **공통 사진 {labels[photo['photo_id']]}**", f"> ![[{path}|400]]", ">"])
                    lines.extend(f"> {note}" for note in photo.get("display_notes", []))
                    if photo.get("display_notes"):
                        lines.append(">")
        common_annotations = {}
        for n, q in enumerate(unit["questions"], 1):
            answer = answer_by_qid[q["qid"]]
            qlines = render_question_header(q, final_question_type(q, answer)).splitlines()
            members = _photo_memberships(context, q)
            for i, item in enumerate(q.get("body", [])):
                if _choice_list_boundary(q["body"], i):
                    qlines.append(">")
                if item["kind"] == "image":
                    member = members[i]
                    if member["photo_id"] in shared:
                        qlines.append(f"> **공통 사진 {labels[member['photo_id']]} 참조**")
                    else:
                        qlines.append(f"> ![[{item['path']}|400]]")
                        photo = next((p for p in photos if p["photo_id"] == member["photo_id"]), {})
                        qlines.extend(f"> {note}" for note in photo.get("display_notes", []))
                else:
                    qlines.append(f"> {item['text']}")
            alines = render_answer(q, answer, indications)
            if indications is not None:
                for group in indications["manifest"]["groups"]:
                    if q["qid"] not in group["target_qids"]:
                        continue
                    photo = next((p for p in photos if context["image_paths"][p["path"]] == group["source_image"]), None)
                    old = f"> > ![[{group['output_image']}|400]]"
                    if photo and unit["grouped"] and old in alines:
                        image_index = alines.index(old)
                        if image_index and alines[image_index - 1] == "> > [!example] 사진 Indication":
                            suffix = " — 공통 표시 참조" if photo["photo_id"] in shared else ""
                            alines[image_index - 1] = f"> > [!example] 사진 {labels[photo['photo_id']]} Indication{suffix}"
                    if photo and photo["photo_id"] in shared:
                        if old in alines:
                            alines.remove(old)
                        common_annotations[photo["photo_id"]] = group["output_image"]
            if unit["grouped"]:
                payload = qlines[0].removeprefix("> [!question] ")
                qlines = _nest_lines(qlines)
                qlines[0] = f"> > [!question] 소문항 {n} — {payload}"
                alines = _nest_lines(alines)
                history = q.get("source_history") or " · ".join(f"{_year_label(y)}년" for y in q["years"])
                alines[0] = f"> > [!answer]- 소문항 {n} 해설 — {history}"
            lines.extend(qlines)
            lines.append(">" if unit["grouped"] else "")
            lines.extend(alines)
            if unit["grouped"]:
                lines.append(">")
        for pid, path in common_annotations.items():
            lines.extend([f"> > [!example]- 공통 사진 {labels[pid]} Indication", f"> > ![[{path}|400]]", ">"])
    return "\n".join(lines).rstrip() + "\n"


def _flatten_shared_markdown(markdown, ir, sort_mode, context):
    """Restore source image occurrences for the existing strict leaf parser/linter."""
    expected = [q for u in _photo_units(ir, sort_mode, context) for q in u["questions"]]
    result, leaf, grouped, in_common = [], -1, False, False
    notes = {f"> {note}" for photo in context["plan"]["photos"] for note in photo.get("display_notes", [])}
    for line in markdown.splitlines():
        if line.startswith("> [!question] [공통사진 문항]"):
            grouped, in_common = True, True
            continue
        if line == "---" or line.startswith("## "):
            grouped, in_common = False, False
            result.append(line)
            continue
        nested = re.match(r"^> > \[!question\] 소문항 \d+ — (\[.*)$", line)
        if nested:
            if leaf >= 0 and result and result[-1] != "---":
                result.extend(["", "---", ""])
            leaf += 1
            in_common = False
            result.append("> [!question] " + nested.group(1))
            continue
        if line.startswith("> [!question] "):
            leaf += 1
        if grouped and line.startswith("> > [!example]- 공통 사진 "):
            in_common = True
            continue
        if grouped and in_common:
            continue
        if grouped:
            line = line[2:] if line.startswith("> ") else "" if line == ">" else line
            if line.startswith("> [!answer]- 소문항 "):
                line = "> [!answer]- 해설"
        if line in notes:
            continue
        if leaf < len(expected) and leaf >= 0 and re.fullmatch(r"> \*\*공통 사진 [A-Z] 참조\*\*", line):
            q = expected[leaf]
            prior_images = sum(s.startswith("> ![[") for s in result[next((i for i in range(len(result)-1,-1,-1) if result[i].startswith("> [!question]")), 0):])
            originals = [item["path"] for item in q.get("body", []) if item["kind"] == "image"]
            if prior_images < len(originals):
                line = f"> ![[{originals[prior_images]}]]"
        line = re.sub(r"(!\[\[[^|\]]+)\|400\]\]", r"\1]]", line)
        result.append(line)
    return "\n".join(result) + "\n"


def render_shared_stem_lines(q: dict) -> list[str]:
    """Render the set question's shared stem box above its own stem."""
    shared = q.get("shared_stem")
    if not shared:
        return []
    lines = [f"> > [!quote] {shared['label']}"]
    lines.extend(f"> > {line}" for line in shared.get("lines", []))
    lines.append(">")
    return lines


def render_stem_statement_lines(statements: list[str]) -> list[str]:
    """Render statements split from a stem as a nested 보기 box below that stem."""
    if not statements:
        return []
    lines = [">", f"> > [!quote] {STATEMENT_LABEL}"]
    lines.extend(f"> > {statement}" for statement in statements)
    lines.append(">")
    return lines


def render_question_header(q: dict, final_type: str) -> str:
    """Preserve an explicit source history; never invent missing question numbers."""
    years = q.get("source_history") or " · ".join(f"{_year_label(year)}년" for year in q.get("years", []))
    suffix = f" {years}" if years else ""
    header = [f"> [!question] [{final_type}]{suffix}"]
    header.extend(render_shared_stem_lines(q))
    stem, statements = split_stem_statements(q["stem"])
    header.append(f"> {stem}")
    header.extend(render_stem_statement_lines(statements))
    return "\n".join(header)


def _choice_list_boundary(body: list[dict], index: int) -> bool:
    """End a Markdown list before source notes become its last choice."""
    if index == 0:
        return False
    previous, current = body[index - 1], body[index]
    return (previous["kind"] == "text" and bool(choice_marker(previous["text"]))
            and current["kind"] == "text" and bool(current["text"].strip())
            and not choice_marker(current["text"]))


def render_question_body(q: dict) -> list[str]:
    """Render immutable body items in their source order."""
    lines = []
    for index, item in enumerate(q.get("body", [])):
        if _choice_list_boundary(q["body"], index):
            lines.append(">")
        if item["kind"] == "image":
            lines.append(f"> ![[{item['path']}]]")
        else:
            lines.append(f"> {item['text']}")
    return lines


def _tip_lines(text: str) -> list[str]:
    return [f"> > {line}" for line in text.split("\n")]


def _evidence_label(evidence: dict) -> str:
    return f"— {evidence['location']} 「{evidence['text']}」"


def _structured_answer_line(answer: dict) -> str:
    correct = " · ".join(answer["correct"])
    return f"**정답 {correct} {answer['correct_text']}**"


def _render_structured_tip_lines(values: list[str]) -> list[str]:
    """Render answer lines with whitespace between semantic block types."""
    rendered = []
    previous_kind = None
    for value in values:
        kind = _answer_line_kind(value)
        if rendered and kind != previous_kind:
            rendered.append("> >")
        rendered.extend(_tip_lines(value))
        previous_kind = kind
    return rendered


def _append_child_callout(
    lines: list[str], kind: str, title: str, body: list[str], collapsed: bool = False
) -> None:
    lines.append(">")
    fold = "- " if collapsed else " "
    lines.append(f"> > [!{kind}]{fold}{title}")
    lines.extend(_render_structured_tip_lines(body))


def _evidence_detail_lines(answer: dict) -> list[str]:
    coverage = answer.get("coverage")
    details = []
    for evidence in answer.get("lecture_evidence", []):
        details.append(f"**강의록 근거** {_evidence_label(evidence)}")
    for evidence in answer.get("transcript_evidence", []):
        if coverage == "conflict":
            details.append(f"**전사본 근거** {_evidence_label(evidence)}")
        else:
            details.append(f"🎙️ 교수님: “{evidence['text']}” — {evidence['location']}")
    return details


def render_answer(q: dict, answer: dict, indications=None) -> list[str]:
    """Render one validated answer in the permitted answer callout structure."""
    coverage = answer.get("coverage")
    lines = ["> [!answer]- 해설", ">"]

    if coverage in ("partial", "conflict") and answer.get("warning"):
        lines.extend(["> > [!warning] 주의", f"> > {answer['warning']}", ">"])

    lines.append("> > [!tip] 답안")
    question_type = final_question_type(q, answer)
    if question_type in OBJECTIVE_TYPES:
        if answer.get("uncertain"):
            lines.extend(_tip_lines("**정답 불확실**"))
        else:
            lines.extend(_tip_lines(_structured_answer_line(answer)))

        if answer.get("standard_textbook_used"):
            lines.append("> >")
            lines.extend(_tip_lines(f"**제공 자료의 한계** — {answer['limitation']}"))
            lines.append("> >")
            lines.extend(
                _tip_lines(f"**표준교과서 보충** — {answer['textbook_supplement']}")
            )
            lines.extend(_tip_lines(f"출처: {answer['textbook_source']}"))
        lines.append("> >")
        lines.extend(_tip_lines(answer["answer_overview"]))
        lines.append("> >")
        for choice in answer.get("choices", []):
            lines.extend(
                _tip_lines(
                    f"- {choice['marker']} ({choice['verdict']}) "
                    f"**{choice['label']}** — {choice['explanation']}"
                )
            )
    else:
        lines.extend(_render_structured_tip_lines(answer.get("essay_lines", [])))

    if _is_nonempty(answer.get("limitation")) and not (
        question_type in OBJECTIVE_TYPES and answer.get("standard_textbook_used")
    ):
        lines.append("> >")
        lines.extend(_tip_lines(f"**제공 자료의 한계** — {answer['limitation']}"))
    if answer.get("standard_textbook_used") and question_type not in OBJECTIVE_TYPES:
        lines.append("> >")
        lines.extend(
            _tip_lines(f"**표준교과서 보충** — {answer['textbook_supplement']}")
        )
        lines.extend(_tip_lines(f"출처: {answer['textbook_source']}"))

    for callout in answer.get("explanation_callouts", []):
        _append_child_callout(
            lines,
            callout["type"],
            callout["title"],
            callout["lines"],
        )

    if indications is not None:
        for callout in _indication_module().indication_callouts(indications, q["qid"]):
            _append_child_callout(lines, callout["type"], callout["title"], callout["lines"])

    evidence_details = _evidence_detail_lines(answer)
    if evidence_details:
        _append_child_callout(lines, "cite", "근거", evidence_details, collapsed=True)
    return lines


def _section_heading(section: dict) -> str:
    if section.get("source_heading"):
        return f"## {section['source_heading']}"
    topic = section.get("topic", "")
    current = section.get("current", "")
    if section.get("kind") == "main" and current not in ("", None, "unknown", "Unknown"):
        # A bare personal name takes the '(… 교수님)' form. A descriptive label such as
        # '출제: 홍장희 (현재 담당: 김인수)' already carries its own punctuation, so wrapping
        # it that way would nest parentheses and misread; keep it as a dash suffix.
        if any(character in current for character in "(:·,"):
            return f"## {topic} — {current}"
        return f"## {topic} ({current} 교수님)"
    return f"## {topic}"


def render_markdown(ir: dict, answers: dict, sort_mode: str = "year-desc", indications=None) -> str:
    """Return Obsidian Markdown from the immutable IR and answer records."""
    if validate_answers(ir, answers):
        raise SkillInputError("Answers failed validation.")
    context = _shared_photo_context(ir)
    if context is not None:
        return _render_grouped_markdown(ir, answers, sort_mode, indications, context)
    answer_by_qid = {answer["qid"]: answer for answer in answers.get("answers", [])}
    lines = [
        "> [!quote] 공지",
        "> 본 자료의 저작권은 **KAISTUDY**에 있습니다.",
        ">",
        "> > [!abstract] 정리 Comment",
    ]
    lines.extend(f"> > {line}" for line in answers.get("comment_lines", []))

    for section in ir.get("sections", []):
        lines.extend(["", _section_heading(section), "", "---", ""])
        questions = ordered_questions(section, sort_mode)
        for index, question in enumerate(questions):
            answer = answer_by_qid.get(question["qid"])
            if answer is None:
                raise SkillInputError(f"Missing answer for question: {question['qid']}")
            lines.extend(
                render_question_header(
                    question, final_question_type(question, answer)
                ).split("\n")
            )
            lines.extend(render_question_body(question))
            lines.append("")
            lines.extend(render_answer(question, answer, indications))
            if index != len(questions) - 1:
                lines.extend(["", "---", ""])
    return "\n".join(lines) + "\n"


def _work_image_relative(value) -> Path:
    """Return one safe attachment-relative path from immutable question data."""
    if not isinstance(value, str) or not value:
        raise SkillInputError("Image path must be a nonempty string.")
    relative = Path(value)
    if (
        relative.is_absolute()
        or len(relative.parts) < 2
        or relative.parts[0] != "동봉 이미지"
        or any(part in ("", ".", "..") for part in relative.parts)
    ):
        raise SkillInputError(f"Invalid image path: {value}")
    return relative


def _work_image_relatives(ir: dict) -> list[Path]:
    """Return deduplicated, normalized work-image paths in Word encounter order."""
    relatives = []
    seen = set()
    for section in ir.get("sections", []):
        for question in section.get("questions", []):
            if not _question_in_scope(question):
                continue
            for item in question.get("body", []):
                if item.get("kind") != "image":
                    continue
                relative = _work_image_relative(item.get("path"))
                normalized = relative.as_posix()
                if normalized not in seen:
                    seen.add(normalized)
                    relatives.append(relative)
    return relatives


def _is_reparse_point(path: Path) -> bool:
    """Recognize symlinks and Windows reparse/junction entries without following them."""
    candidate = Path(path)
    try:
        if candidate.is_symlink():
            return True
        isjunction = getattr(os.path, "isjunction", None)
        if isjunction is not None and isjunction(candidate):
            return True
        attributes = getattr(candidate.lstat(), "st_file_attributes", 0)
        return bool(attributes & getattr(stat, "FILE_ATTRIBUTE_REPARSE_POINT", 0x400))
    except OSError:
        return False


def _assert_no_reparse_path(path: Path) -> None:
    """Reject any existing reparse component from the filesystem anchor to path."""
    absolute = Path(os.path.abspath(path))
    current = Path(absolute.anchor)
    for part in absolute.parts[1:]:
        current /= part
        if current.exists() and _is_reparse_point(current):
            raise SkillInputError(f"Reparse-point path is not allowed: {current}", "reparse_point")


def _assert_physical_containment(root: Path, candidate: Path) -> None:
    """Require lexical and resolved containment with no reparse components."""
    root_absolute = Path(os.path.abspath(root))
    candidate_absolute = Path(os.path.abspath(candidate))
    try:
        candidate_absolute.relative_to(root_absolute)
    except ValueError as error:
        raise SkillInputError(f"Path escapes its root: {candidate}", "path_escape") from error
    _assert_no_reparse_path(root_absolute)
    _assert_no_reparse_path(candidate_absolute)
    root_resolved = root_absolute.resolve(strict=True)
    candidate_resolved = candidate_absolute.resolve(strict=True)
    try:
        candidate_resolved.relative_to(root_resolved)
    except ValueError as error:
        raise SkillInputError(f"Resolved path escapes its root: {candidate}", "path_escape") from error


def _referenced_images(ir: dict, work_root: Path) -> list[tuple[Path, Path]]:
    images = []
    if not work_root.is_dir():
        raise SkillInputError(f"Missing work directory: {work_root}")
    _assert_no_reparse_path(work_root)
    image_root = work_root / "동봉 이미지"
    for relative in _work_image_relatives(ir):
        source = work_root / relative
        if not source.is_file():
            raise SkillInputError(f"Missing referenced image: {source}")
        _assert_physical_containment(image_root, source)
        images.append((source, relative))
    return images


def _indication_module():
    """Load the optional skill-local helper without changing global import paths."""
    name = "_yama_indications"
    if name not in sys.modules:
        spec = importlib.util.spec_from_file_location(name, Path(__file__).with_name("indications.py"))
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        sys.modules[name] = module
    return sys.modules[name]


def _load_indications(path, ir, *, final_root=None):
    module = _indication_module()
    try:
        validated = module.load_and_validate_indications(path, ir, final_root=final_root)
        manifest = validated["manifest"]
        if manifest["scope"]["min_year"] != MIN_YEAR:
            raise module.IndicationError("Indication min_year differs from the active filter")
        visible = {q["qid"] for section in ir["sections"] for q in section["questions"] if _question_in_scope(q)}
        if not set(manifest["scope"]["selected_qids"]) <= visible:
            raise module.IndicationError("Indication scope includes filtered questions")
        return validated
    except module.IndicationError as error:
        raise SkillInputError(str(error), "invalid_indications") from error


def _durable_indications_path(output):
    return Path(output).with_suffix(".indications.json")


def _final_indications(path, ir, output):
    durable = _durable_indications_path(output)
    if _sha256_file(path) != _sha256_file(durable):
        raise SkillInputError("Indication manifest differs from the durable final bundle.")
    return _load_indications(durable, ir, final_root=Path(output).parent)


def emit_markdown(
    ir: dict, answers: dict, out_path: Path, sort_mode: str = "year-desc", indications=None
) -> Path:
    """Validate and emit Markdown plus exactly its referenced image attachments."""
    issues = validate_answers(ir, answers)
    if issues:
        raise SkillInputError("Answers failed validation.")
    _require_photo_review(ir)
    destination = Path(out_path).absolute()
    _assert_no_reparse_path(destination)
    if indications is None and (
        _durable_indications_path(destination).exists() or
        (destination.is_file() and "[!example] 사진 Indication" in destination.read_text(encoding="utf-8"))
    ):
        raise SkillInputError("Indication manifest is required to replace an annotated bank.")
    validated = _load_indications(indications, ir) if indications is not None else None
    work_root = Path(ir.get("meta", {}).get("work_root", ""))
    images = _referenced_images(ir, work_root)
    if validated is not None:
        protected = [Path(ir["meta"]["source_docx"]), Path(indications)]
        protected.extend(Path(item["path"]) for item in validated["assets"])
        if any(destination.resolve() == source.resolve() or
               (destination.exists() and destination.samefile(source)) for source in protected):
            raise SkillInputError("Indication output aliases a protected source artifact.")
        files = {relative.as_posix(): source for source, relative in images}
        for item in validated["assets"]:
            relative, source = item["relative"], Path(item["path"])
            if relative in files and _sha256_file(files[relative]) != item["sha256"]:
                raise SkillInputError(f"Indication asset collision with original image: {relative}")
            files[relative] = source
        durable = _durable_indications_path(destination)
        if durable.exists() and _sha256_file(durable) != validated["manifest_sha256"]:
            if not destination.is_file() or "[!example] 사진 Indication" not in destination.read_text(encoding="utf-8"):
                raise SkillInputError(f"Indication manifest collision: {durable}")
            _load_indications(durable, ir, final_root=destination.parent)
        if durable.name in files:
            raise SkillInputError("Indication manifest asset collision.")
        files[durable.name] = Path(indications)
        images = [(source, Path(relative)) for relative, source in files.items()]
        # Preflight every target before staging or replacing any existing output.
        for source, relative in images:
            target = destination.parent / relative
            _assert_no_reparse_path(target)
            if target == destination or (target.exists() and (not target.is_file() or
                    (target != durable and _sha256_file(target) != _sha256_file(source)))):
                raise SkillInputError(f"Indication asset collision: {target}")
    markdown = render_markdown(ir, answers, sort_mode, indications=validated)
    shared_bundle = None
    if ir.get("meta", {}).get("shared_photos"):
        sidecar = destination.with_suffix(".shared-photos.json")
        _assert_no_reparse_path(sidecar)
        if destination.resolve() == Path(ir["meta"]["source_docx"]).resolve():
            raise SkillInputError("Output aliases the original Word.", "source_collision")
        for source, relative in images:
            target = destination.parent / relative
            _assert_no_reparse_path(target)
            if target.exists() and (not target.is_file() or _sha256_file(target) != _sha256_file(source)):
                raise SkillInputError(f"Original alias collision: {relative}", "image_collision")
        shared_bundle = {"schema": "yama-shared-photo-bank/1", "ir": ir, "sort_mode": sort_mode,
                         "min_year": MIN_YEAR, "markdown_sha256": _sha256_bytes(markdown.encode("utf-8"))}
    try:
        destination.parent.mkdir(parents=True, exist_ok=True)
        _assert_no_reparse_path(destination.parent)
        with tempfile.TemporaryDirectory(
            prefix=".yama-emit-", dir=destination.parent
        ) as stage_name:
            stage = Path(stage_name)
            staged_markdown = stage / "output.md"
            staged_markdown.write_text(markdown, encoding="utf-8", newline="\n")
            if shared_bundle is not None:
                write_json(stage / "shared.json", shared_bundle)
            staged_images = []
            for source, relative in images:
                staged = stage / relative
                staged.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(source, staged)
                if _sha256_file(source) != _sha256_file(staged):
                    raise SkillInputError(f"Staged image digest mismatch: {relative}")
                staged_images.append((staged, relative))

            for staged, relative in staged_images:
                target = destination.parent / relative
                target.parent.mkdir(parents=True, exist_ok=True)
                _assert_no_reparse_path(target.parent)
                if target.exists() and _is_reparse_point(target):
                    raise SkillInputError(f"Reparse-point target is not allowed: {target}")
                os.replace(staged, target)
            os.replace(staged_markdown, destination)
            if shared_bundle is not None:
                os.replace(stage / "shared.json", destination.with_suffix(".shared-photos.json"))
    except SkillInputError:
        raise
    except OSError as error:
        raise SkillInputError(f"Cannot emit staged output: {error}") from error
    return destination


def _load_json_object(path: Path) -> dict:
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError) as error:
        raise SkillInputError(f"Cannot read JSON file: {path}") from error
    if not isinstance(value, dict):
        raise SkillInputError(f"JSON top level must be an object: {path}")
    return value


QUESTION_HEADER = re.compile(r"^\[!question\]\s+\[([^\]]+)\](?:\s+(.*))?$")
CALLOUT = re.compile(r"^\[!([^\]]+)\](.*)$")


def _quote_parts(line: str) -> tuple[int, str] | None:
    match = re.match(r"^((?:> ?)+)(.*)$", line)
    if not match:
        return None
    return match.group(1).count(">"), match.group(2)


def _skip_shared_stem_block(lines: list[str], start: int) -> int:
    """Return the first index after a question's shared stem box, if one is present."""
    parts = _quote_parts(lines[start]) if start < len(lines) else None
    if not parts or parts[0] != 2:
        return start
    callout = CALLOUT.match(parts[1])
    if (
        callout is None
        or callout.group(1) != "quote"
        or not callout.group(2).strip().startswith(SHARED_STEM_LABEL)
    ):
        return start
    index = start + 1
    while index < len(lines):
        parts = _quote_parts(lines[index])
        if not parts or parts[0] != 2:
            break
        index += 1
    if index < len(lines) and lines[index] == ">":
        index += 1
    return index


def _normal_shared_stem(shared) -> tuple | None:
    if not isinstance(shared, dict):
        return None
    return (
        _normal_body_line(shared.get("label", "")),
        tuple(_normal_body_line(line) for line in shared.get("lines", [])),
    )


def _question_body_lines(question: dict) -> list[str]:
    lines = [question.get("stem", "")]
    for item in question.get("body", []):
        if item.get("kind") == "image":
            lines.append(f"![[{item.get('path', '')}]]")
        elif item.get("kind") == "text":
            lines.append(item.get("text", ""))
    return lines


def _normal_body_line(line: str) -> str:
    return re.sub(r"\s+", " ", line).strip()


def parse_markdown_questions(markdown: str, ir=None, sort_mode="year-desc") -> list[dict]:
    """Recover question records from emitted Markdown without relying on internal qids."""
    if "> [!question] [공통사진 문항]" in markdown:
        if ir is None or not ir.get("meta", {}).get("shared_photos"):
            raise SkillInputError("Grouped Markdown requires its durable source manifest.", "shared_manifest_required")
        markdown = _flatten_shared_markdown(markdown, ir, sort_mode, _shared_photo_context(ir))
    lines = markdown.splitlines()
    parsed = []
    section = ""
    index = 0
    while index < len(lines):
        line = lines[index]
        if line.startswith("## "):
            section = line[3:]
            index += 1
            continue
        parts = _quote_parts(line)
        header = QUESTION_HEADER.match(parts[1]) if parts and parts[0] == 1 else None
        if header is None:
            index += 1
            continue

        years = list(dict.fromkeys(_year_value(token) for token in YEAR_TOKEN.findall(header.group(2) or "")))
        body_lines = []
        shared_stem = None
        in_statements = False
        has_answer = False
        index += 1
        while index < len(lines):
            current = lines[index]
            current_parts = _quote_parts(current)
            if current == "---" or current.startswith("## "):
                break
            if current_parts and current_parts[0] == 2 and not body_lines:
                shared_content = current_parts[1]
                shared_callout = CALLOUT.match(shared_content)
                if shared_callout is not None and shared_callout.group(1) == "quote":
                    shared_stem = {
                        "label": shared_callout.group(2).strip(),
                        "lines": [],
                    }
                elif shared_stem is not None and shared_content:
                    shared_stem["lines"].append(shared_content)
            elif current_parts and current_parts[0] == 2 and body_lines:
                # 문두 아래의 중첩 상자는 렌더러가 stem에서 떼어낸 보기다. 원래 한 줄로 되돌려야
                # 불변 원본과의 본문 대조가 성립한다.
                statement_content = current_parts[1]
                statement_callout = CALLOUT.match(statement_content)
                if statement_callout is not None and statement_callout.group(1) == "quote":
                    in_statements = statement_callout.group(2).strip() == STATEMENT_LABEL
                elif in_statements and statement_content:
                    _fold_stem_statement(body_lines, statement_content)
            if current_parts and current_parts[0] == 1:
                current_content = current_parts[1]
                if QUESTION_HEADER.match(current_content):
                    break
                if current_content:
                    in_statements = False
                if current_content.startswith("[!answer]"):
                    has_answer = True
                    while index < len(lines) and lines[index] != "---" and not lines[index].startswith("## "):
                        next_parts = _quote_parts(lines[index])
                        if (
                            index != 0
                            and next_parts
                            and next_parts[0] == 1
                            and QUESTION_HEADER.match(next_parts[1])
                        ):
                            break
                        index += 1
                    break
                if current_content:
                    body_lines.append(current_content)
            index += 1
        parsed.append(
            {
                "type": header.group(1),
                "years": years,
                "source_history": (header.group(2) or "").strip(),
                "shared_stem": shared_stem,
                "body_lines": body_lines,
                "output_position": len(parsed),
                "section": section,
                "has_answer": has_answer,
            }
        )
    return parsed


IMAGE_LINK = re.compile(r"^!\[\[([^|\]]+)(?:\|[^\]]*)?\]\]$")


def _find_vault_image(md_path: Path, link_path: str) -> Path | None:
    """Resolve an Obsidian wikilink image path against the vault, not just the work dir."""
    direct = md_path.parent / link_path
    if direct.is_file():
        return direct
    basename = Path(link_path).name
    search_root = md_path.parent
    for _ in range(3):
        if search_root.parent == search_root:
            break
        search_root = search_root.parent
    for match in search_root.rglob(basename):
        return match
    return None


def _set_run_font(run, size=10.5, bold=False, italic=False):
    """숙방(해환) 양식 폰트 규칙: 라틴은 Times New Roman, 한글은 바탕."""
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), "바탕")


def _keep_block(paragraphs):
    """문항 블록이 페이지 경계에서 갈라지지 않도록 keep 속성 부여."""
    for p in paragraphs:
        p.paragraph_format.keep_together = True
    for p in paragraphs[:-1]:
        p.paragraph_format.keep_with_next = True


def _add_page_number(section):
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


def _render_section_heading(document, text, size=13):
    p = document.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(6)
    _set_run_font(p.add_run(text), size, bold=True)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:color"), "999999")
    pBdr.append(bottom)
    pPr.append(pBdr)
    return p


def _word_questions_from_markdown(markdown: str) -> list[dict]:
    """parse_markdown_questions과 달리, Word 문항 번호 표기(태그)와 줄바꿈 정보를 그대로 보존한다."""
    if "> [!question] [공통사진 문항]" in markdown:
        raise SkillInputError("Grouped Markdown requires its durable source manifest.", "shared_manifest_required")
    lines = markdown.splitlines()
    parsed = []
    section = ""
    index = 0
    while index < len(lines):
        line = lines[index]
        if line.startswith("## "):
            section = line[3:]
            index += 1
            continue
        parts = _quote_parts(line)
        header = QUESTION_HEADER.match(parts[1]) if parts and parts[0] == 1 else None
        if header is None:
            index += 1
            continue

        tag = (header.group(2) or "").strip()
        body_lines = []
        shared_stem = None
        in_statements = False
        index += 1
        while index < len(lines):
            current = lines[index]
            current_parts = _quote_parts(current)
            if current == "---" or current.startswith("## "):
                break
            if current_parts and current_parts[0] == 2 and not any(body_lines):
                content = current_parts[1]
                callout = CALLOUT.match(content)
                if callout is not None and callout.group(1) == "quote":
                    shared_stem = {"label": callout.group(2).strip(), "lines": []}
                elif shared_stem is not None and content:
                    if re.search(r"!\[", content):
                        raise SkillInputError(
                            "A shared-stem image cannot be represented by the text-box renderer.",
                            "shared_stem_image",
                        )
                    shared_stem["lines"].append(content)
            elif current_parts and current_parts[0] == 2 and any(body_lines):
                # 보기 상자는 Word 문두 한 문단에서 갈라져 나온 것이므로 되돌려 붙인다.
                # 상자를 여는 부모 깊이 빈 줄도 함께 걷어야 빈 문단이 생기지 않는다.
                content = current_parts[1]
                callout = CALLOUT.match(content)
                if callout is not None and callout.group(1) == "quote":
                    in_statements = callout.group(2).strip() == STATEMENT_LABEL
                    if in_statements:
                        while body_lines and not body_lines[-1].strip():
                            body_lines.pop()
                elif in_statements and content:
                    _fold_stem_statement(body_lines, content)
            if current_parts and current_parts[0] == 1:
                current_content = current_parts[1]
                if QUESTION_HEADER.match(current_content):
                    break
                if in_statements and not current_content.strip():
                    # 보기 상자를 닫는 부모 깊이 빈 줄은 Word 본문으로 옮기지 않는다.
                    in_statements = False
                    index += 1
                    continue
                if current_content.strip():
                    in_statements = False
                if current_content.startswith("[!answer]"):
                    while index < len(lines) and lines[index] != "---" and not lines[index].startswith("## "):
                        next_parts = _quote_parts(lines[index])
                        if (
                            index != 0
                            and next_parts
                            and next_parts[0] == 1
                            and QUESTION_HEADER.match(next_parts[1])
                        ):
                            break
                        index += 1
                    break
                body_lines.append(current_content)
            index += 1
        while body_lines and not body_lines[0].strip():
            body_lines.pop(0)
        if not body_lines:
            raise SkillInputError("Question stem must not be empty.", "empty_stem")
        years = list(dict.fromkeys(YEAR_TOKEN.findall(tag)))
        if not years:
            years = [UNKNOWN_YEAR_LABEL]
        parsed.append({"tag": tag, "years": years, "body_lines": body_lines,
                       "shared_stem": shared_stem, "section": section})
    return parsed


def _strip_word_markdown(text: str) -> str:
    """Remove display-only emphasis for Word, without weakening the Markdown QC."""
    for marker in ("**", "__", "~~", "`", "*"):
        pattern = re.escape(marker) + r"(?=\S)(.+?)(?<=\S)" + re.escape(marker)
        text = re.sub(pattern, r"\1", text)
    return text


def _new_layout(document, *, source_dirs):
    scripts = Path(__file__).resolve().parents[2] / "yama-chapter-word" / "scripts"
    if str(scripts) not in sys.path:
        sys.path.insert(0, str(scripts))
    from yama_layout import YamaLayout
    return YamaLayout(document, source_dirs=source_dirs)


def _table_paragraphs(table):
    """Walk each physical cell once, including paragraphs in nested tables."""
    seen = set()
    for row in table.rows:
        for cell in row.cells:
            if cell._tc in seen:
                continue
            seen.add(cell._tc)
            for child in cell._tc.iterchildren():
                if child.tag == qn("w:p"):
                    yield Paragraph(child, cell)
                elif child.tag == qn("w:tbl"):
                    yield from _table_paragraphs(Table(child, cell))


def _word_text_lines(document):
    lines = []
    for child in document.element.body.iterchildren():
        paragraphs = ([Paragraph(child, document)] if child.tag == qn("w:p")
                      else _table_paragraphs(Table(child, document)) if child.tag == qn("w:tbl") else [])
        for paragraph in paragraphs:
            lines.extend(line for line in paragraph.text.splitlines() if line.strip())
    return lines


def _build_word_from_shared_markdown(markdown, md_path, out_path, title):
    sidecar = md_path.with_suffix(".shared-photos.json")
    bundle = _load_json_object(sidecar)
    ir = bundle.get("ir", {})
    verify_ir_provenance(ir)
    global MIN_YEAR
    MIN_YEAR = bundle.get("min_year")
    _verify_shared_sidecar(md_path, ir, bundle["sort_mode"])
    local_ir = copy.deepcopy(ir)
    local_ir["meta"]["work_root"] = str(md_path.parent)
    context = _shared_photo_context(local_ir)
    flat = _flatten_shared_markdown(markdown, local_ir, bundle["sort_mode"], context)
    reparsed = parse_markdown_questions(flat)
    issues = compare_question_data(local_ir, reparsed, bundle["sort_mode"])
    if issues:
        raise SkillInputError(f"Grouped source questions changed: {issues}", "grouping_drift")
    order = [q["qid"] for u in _photo_units(local_ir, bundle["sort_mode"], context) for q in u["questions"]]
    paths = {original: md_path.parent / relative for original, relative in context["image_paths"].items()}
    try:
        return _photo_word_module().build_shared_photo_docx(context["payload"], context["manifest"],
                  paths, out_path=out_path, title=title, question_ids=order)
    except ValueError as error:
        raise SkillInputError(str(error), "grouping_drift") from error


def _legacy_photo_word_inventory(questions, markdown, md_path, out_path):
    """Prepare review evidence; never publish a photo Word without its source plan."""
    generic, paths, missing = [], {}, []
    for index, question in enumerate(questions):
        images = []
        for bi, line in enumerate(question["body_lines"][1:]):
            match = IMAGE_LINK.match(line.strip())
            if match:
                reference = match.group(1)
                path = _find_vault_image(md_path, reference)
                if path is None:
                    missing.append(reference)
                else:
                    paths[reference] = path
                images.append({"path": reference, "body_index": bi, "image_index": 0})
        generic.append({"id": f"q{index + 1:03}", "section": question["section"], "images": images,
                        "payload": {"source_question": copy.deepcopy(question)}})
    report = {"verdict": "CHECK", "source_content_ok": False, "questions": len(questions),
              "missing_images": list(dict.fromkeys(missing)), "issues": [
                  "Photo Markdown requires a reviewed question-only Word and its shared-photo source manifest. "
                  "Review this inventory, rebuild with yama-chapter-word, and parse the measured Word."]}
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if not missing:
        inventory = _shared_photo_module().prepare_manifest(generic, _sha256_bytes(markdown.encode("utf-8")), paths)
        review_path = out_path.with_suffix(".photo-review.json")
        write_json(review_path, inventory)
        report["photo_review"] = str(review_path.resolve())
    write_json(out_path.with_suffix(".layout-qc.json"), report)
    return report


def build_word_from_markdown(markdown: str, md_path: Path, out_path: Path, title: str) -> dict:
    """Reverse of the Word→Obsidian pipeline: strip answers, keep questions in order,
    rendered in the yama-chapter-word 숙방(해환) 양식 — 바탕체 10.5pt, A4, 페이지 번호,
    주제(섹션) 전환마다 페이지 나눔, keep-together 문항 블록."""
    if md_path.with_suffix(".shared-photos.json").exists() or "> [!question] [공통사진 문항]" in markdown:
        return _build_word_from_shared_markdown(markdown, md_path, out_path, title)
    questions = _word_questions_from_markdown(markdown)
    if not questions:
        raise SkillInputError("No questions found in the Markdown source.", "no_questions")
    if any(IMAGE_LINK.match(line.strip()) for question in questions for line in question["body_lines"]):
        return _legacy_photo_word_inventory(questions, markdown, md_path, out_path)

    document = Document()
    section = document.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.top_margin = section.bottom_margin = Cm(2.2)
    section.left_margin = section.right_margin = Cm(2.2)
    _add_page_number(section)

    image_paths = {}
    for question in questions:
        for line in question["body_lines"]:
            match = IMAGE_LINK.match(line.strip())
            if match:
                image_paths[match.group(1)] = _find_vault_image(md_path, match.group(1))
    source_dirs = sorted({path.parent for path in image_paths.values() if path is not None})
    layout = _new_layout(document, source_dirs=source_dirs)

    title_paragraph = document.add_paragraph()
    title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_run_font(title_paragraph.add_run(title), 16, bold=True)

    missing_images = []
    expected_lines = [title]
    current_section = None
    for question_number, question in enumerate(questions, start=1):
        body_lines = question["body_lines"]

        if question["section"] != current_section:
            if current_section is not None:
                document.add_page_break()
            current_section = question["section"]
            if current_section:
                _render_section_heading(document, current_section)
                expected_lines.append(current_section)

        start = len(document.element.body)
        paras = []
        shared = question["shared_stem"]
        if shared:
            table = document.add_table(rows=1, cols=1)
            table.style = "Table Grid"
            for index, line in enumerate([shared["label"], *shared["lines"]]):
                paragraph = table.cell(0, 0).paragraphs[0] if index == 0 else table.cell(0, 0).add_paragraph()
                text = _strip_word_markdown(line)
                _set_run_font(paragraph.add_run(text), 10.5, bold=index == 0)
                expected_lines.append(text)
        stem_paragraph = document.add_paragraph()
        stem_paragraph.paragraph_format.space_before = Pt(14)
        stem_paragraph.paragraph_format.space_after = Pt(4)
        tag_prefix = f"[{','.join(question['years'])}] "
        stem_text = f"{tag_prefix}{_strip_word_markdown(body_lines[0])}"
        _set_run_font(stem_paragraph.add_run(stem_text), 10.5, bold=True)
        expected_lines.append(stem_text)
        paras.append(stem_paragraph)
        if question["tag"]:
            history = document.add_paragraph()
            history.paragraph_format.left_indent = Cm(0.4)
            history.paragraph_format.space_after = Pt(1)
            history_text = f"※ 출제 이력: {question['tag']}"
            _set_run_font(history.add_run(history_text), 9, italic=True)
            expected_lines.append(history_text)
            paras.append(history)

        prev_blank = False
        for line in body_lines[1:]:
            if not line.strip():
                prev_blank = True
                continue
            image_match = IMAGE_LINK.match(line.strip())
            if image_match:
                image_path = image_paths[image_match.group(1)]
                image_paragraph = document.add_paragraph()
                image_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if image_path is None:
                    missing_images.append(image_match.group(1))
                    _set_run_font(
                        image_paragraph.add_run(f"[이미지 누락: {image_match.group(1)}]"), 9, italic=True
                    )
                    expected_lines.append(f"[이미지 누락: {image_match.group(1)}]")
                else:
                    image_paragraph.add_run().add_picture(str(image_path), width=Cm(12))
                paras.append(image_paragraph)
                prev_blank = False
                continue
            body_paragraph = document.add_paragraph()
            body_paragraph.paragraph_format.left_indent = Cm(0.4)
            body_paragraph.paragraph_format.space_before = Pt(6 if prev_blank else 0)
            body_paragraph.paragraph_format.space_after = Pt(1)
            text = _strip_word_markdown(line)
            _set_run_font(body_paragraph.add_run(text), 10.5,
                          bold=bool(re.fullmatch(r"\*\*.+\*\*", line)),
                          italic="📝 병합 공시:" in text)
            expected_lines.append(text)
            paras.append(body_paragraph)
            prev_blank = False
        _keep_block(paras)
        layout.add_block(start, f"q{question_number:03d}")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    report = layout.save(out_path)
    saved = Document(out_path)
    actual_lines = _word_text_lines(saved)
    source_count = sum(bool((parts := _quote_parts(line)) and parts[0] == 1
                            and QUESTION_HEADER.match(parts[1])) for line in markdown.splitlines())
    actual_count = sum(bool(YEAR_PREFIX.match(p.text) and _is_bold(p) and _is_unindented(p))
                       for p in saved.paragraphs)
    text_match = expected_lines == actual_lines
    counts_match = source_count == len(questions) == actual_count
    report.update({
        "questions": len(questions),
        "sections": len({q["section"] for q in questions}),
        "missing_images": missing_images,
        "question_counts": {"markdown": source_count, "parsed": len(questions), "docx": actual_count,
                            "match": counts_match},
        "text_integrity": {"match": text_match, "expected_lines": len(expected_lines),
                           "actual_lines": len(actual_lines)},
    })
    source_checks = {"source_text_integrity": text_match, "source_question_count": counts_match,
                     "all_source_images_present": not missing_images}
    report.setdefault("checks", {}).update(source_checks)
    for name, passed in source_checks.items():
        if not passed:
            report.setdefault("issues", []).append(f"QC 검사 실패: {name}")
    if missing_images or not text_match or not counts_match:
        report["verdict"] = "CHECK"
    write_json(out_path.with_suffix(".layout-qc.json"), report)
    return report


def lint_markdown(markdown: str, ir=None, sort_mode="year-desc") -> list[dict]:
    """Return deterministic structural Markdown issues without interpreting medical content."""
    if "> [!question] [공통사진 문항]" in markdown:
        if ir is None:
            return [{"qid": "document", "code": "shared_manifest_required", "detail": "Grouped Markdown needs its immutable source manifest."}]
        markdown = _flatten_shared_markdown(markdown, ir, sort_mode, _shared_photo_context(ir))
    issues = []

    def issue(code: str, detail: str) -> None:
        issues.append({"qid": "document", "code": code, "detail": detail})

    lines = markdown.splitlines()
    callouts = []
    answer_positions = []
    question_positions = []
    for index, line in enumerate(lines):
        parts = _quote_parts(line)
        if not parts:
            continue
        depth, content = parts
        callout = CALLOUT.match(content)
        if not callout:
            continue
        kind, suffix = callout.groups()
        callouts.append((index, depth, kind, suffix))
        if kind == "question":
            question_positions.append(index)
            header = QUESTION_HEADER.match(content)
            if depth != 1:
                issue("callout_depth", "question callout must be at parent depth")
            if header is None or header.group(1) not in VALID_TYPES:
                issue("question_type", "question callout must use a standard bracketed type")
            body_index = _skip_shared_stem_block(lines, index + 1)
            if body_index >= len(lines):
                issue("header_body", "question header must be followed by a body line")
            else:
                next_parts = _quote_parts(lines[body_index])
                if not next_parts or next_parts[0] != 1 or not next_parts[1] or next_parts[1].startswith("[!"):
                    issue("header_body", "question header must be followed by a parent-depth body line")
        elif kind == "answer":
            answer_positions.append(index)
            if index == 0 or lines[index - 1] != "":
                issue(
                    "callout_boundary",
                    "answer callout must be preceded by an unquoted empty line",
                )
            if depth != 1 or suffix.strip() != "- 해설":
                issue("forbidden_callout", "only the standard answer callout is permitted")
            elif index + 1 >= len(lines) or lines[index + 1] != ">":
                issue("header_body", "answer header must be followed by a blank parent-depth line")
        elif kind in ANSWER_CHILD_CALLOUT_TYPES:
            if depth != 2:
                issue("callout_depth", f"{kind} callout must be nested at depth two")
            if kind == "tip" and suffix.strip() != "답안":
                issue("tip_label", "tip callout must use the 답안 label")
            elif kind == "warning" and suffix.strip() != "주의":
                issue("callout_label", "warning callout must use the 주의 label")
            elif kind == "cite" and suffix.strip() != "- 근거":
                issue("callout_label", "cite callout must be collapsed and use the 근거 label")
            elif kind in EXPLANATION_CALLOUT_TYPES and not suffix.strip():
                issue("callout_label", f"{kind} callout requires a title")
        elif kind == "check":
            issue("forbidden_callout", "[!check] is forbidden")
        elif kind == "abstract":
            if not (depth == 2 and content == "[!abstract] 정리 Comment" and index < 8):
                issue("forbidden_callout", "answer-form [!abstract] is forbidden")
        elif kind == "quote":
            if depth == 2 and suffix.strip() == STATEMENT_LABEL:
                # 보기 상자는 자기 문두 바로 아래에만 설 수 있다. 문두 없이 서면 공통지문
                # 자리와 구분되지 않아, 재파싱 때 붙일 문두를 고를 수 없다.
                previous = next(
                    (
                        _quote_parts(lines[position])
                        for position in range(index - 1, -1, -1)
                        if (_quote_parts(lines[position]) or (0, ""))[1].strip()
                    ),
                    None,
                )
                if previous is None or previous[0] != 1 or previous[1].startswith("[!"):
                    issue("statement_box_position", "보기 box must follow its question stem")
            elif depth == 2 and not suffix.strip().startswith(SHARED_STEM_LABEL):
                issue("callout_label", "nested quote callout must be a 공통지문 or 보기 box")
        elif kind != "quote":
            issue("callout_type", f"nonstandard callout type: {kind}")

    table_rows = []
    for index, line in enumerate(lines):
        parts = _quote_parts(line)
        if not parts:
            continue
        depth, content = parts
        cells = _table_cells(content)
        if cells:
            table_rows.append((index, depth, cells))

    table_groups = []
    current_group = []
    for row in table_rows:
        if current_group and (
            row[0] != current_group[-1][0] + 1 or row[1] != current_group[-1][1]
        ):
            table_groups.append(current_group)
            current_group = []
        current_group.append(row)
    if current_group:
        table_groups.append(current_group)

    for group in table_groups:
        indexes = [row[0] for row in group]
        counts = [len(row[2]) for row in group]
        if len(set(counts)) != 1:
            issue("table_columns", "rendered Markdown table column counts differ")
        start, end, depth = indexes[0], indexes[-1], group[0][1]
        for neighbor in (start - 1, end + 1):
            if not 0 <= neighbor < len(lines):
                continue
            neighbor_parts = _quote_parts(lines[neighbor])
            if not neighbor_parts or neighbor_parts[0] != depth:
                continue
            neighbor_content = neighbor_parts[1]
            if (
                neighbor_content
                and not _table_cells(neighbor_content)
                and not neighbor_content.startswith("[!")
            ):
                issue(
                    "table_separation",
                    "rendered Markdown table must be separated from adjacent content",
                )

    parsed = parse_markdown_questions(markdown)
    if len(answer_positions) != len(parsed) or any(not item["has_answer"] for item in parsed):
        issue("answer_count", "each question must have exactly one answer callout")

    for answer_position in answer_positions:
        stop = next(
            (position for position in question_positions if position > answer_position),
            len(lines),
        )
        answer_callouts = [
            entry
            for entry in callouts
            if answer_position < entry[0] < stop and entry[2] in ANSWER_CHILD_CALLOUT_TYPES
        ]
        kinds = [entry[2] for entry in answer_callouts]
        valid_tips = [
            entry
            for entry in answer_callouts
            if entry[1] == 2 and entry[2] == "tip" and entry[3].strip() == "답안"
        ]
        if not valid_tips:
            issue("missing_tip", "each answer requires one depth-two [!tip] 답안")
        elif len(valid_tips) > 1:
            issue("tip_count", "each answer requires exactly one depth-two [!tip] 답안")
        if "tip" in kinds:
            tip_position = answer_callouts[kinds.index("tip")][0]
            if "warning" in kinds and answer_callouts[kinds.index("warning")][0] > tip_position:
                issue("callout_order", "warning must precede tip")
            for entry in answer_callouts:
                if entry[2] in (*EXPLANATION_CALLOUT_TYPES, "cite") and entry[0] < tip_position:
                    issue("callout_order", f"{entry[2]} callout must follow the primary tip")
        if kinds.count("cite") > 1:
            issue("callout_count", "each answer permits at most one evidence callout")
        for previous, current in zip(answer_callouts, answer_callouts[1:]):
            if ">" not in lines[previous[0] + 1 : current[0]]:
                issue(
                    "child_callout_separator",
                    "answer child callouts require a blank parent-depth separator",
                )

    section_positions = [index for index, line in enumerate(lines) if line.startswith("## ")]
    for section_position in section_positions:
        next_question = next((position for position in question_positions if position > section_position), None)
        if next_question is not None and "---" not in lines[section_position + 1 : next_question]:
            issue("separator", "section header must be followed by a separator")
    for previous, current in zip(question_positions, question_positions[1:]):
        if "---" not in lines[previous + 1 : current]:
            issue("separator", "questions must be separated by ---")
    return issues


def _expected_markdown_questions(
    ir: dict, sort_mode: str, answers: dict | None = None
) -> list[dict]:
    expected = []
    answer_by_qid = {
        record.get("qid"): record
        for record in (answers or {}).get("answers", [])
        if isinstance(record, dict)
    }
    context = _shared_photo_context(ir)
    source_units = (_photo_units(ir, sort_mode, context) if context else
                    [{"section": s, "questions": ordered_questions(s, sort_mode)} for s in ir.get("sections", [])])
    for unit in source_units:
        section = unit["section"]
        for question in unit["questions"]:
            answer = answer_by_qid.get(question.get("qid"))
            expected_type = (
                final_question_type(question, answer)
                if isinstance(answer, dict)
                else question.get("type", "")
            )
            expected.append(
                {
                    "qid": question.get("qid", "document"),
                    "type": expected_type,
                    "years": question.get("years", []),
                    "source_history": question.get("source_history") or " · ".join(
                        f"{_year_label(year)}년" for year in question.get("years", [])),
                    "shared_stem": question.get("shared_stem"),
                    "body_lines": _question_body_lines(question),
                    "section": _section_heading(section)[3:],
                }
            )
    return expected


def _issue_signature(question: dict) -> tuple:
    return (
        question["type"],
        # Word 태그는 [25, 21]처럼 내림차순이고 렌더된 '※ 출제 이력' 헤더는 오름차순이다.
        # 연도 집합이 같으면 같은 문항이므로 순서로 갈라서는 안 된다.
        tuple(sorted(question["years"])),
        question.get("source_history", ""),
        question["section"],
        _normal_shared_stem(question.get("shared_stem")),
        tuple(_normal_body_line(line) for line in question["body_lines"]),
    )


def compare_question_data(
    ir: dict,
    reparsed: list[dict],
    sort_mode: str,
    answers: dict | None = None,
) -> list[dict]:
    """Compare output-order records against the immutable source question content."""
    issues = []

    def issue(qid: str, code: str, detail: str) -> None:
        issues.append({"qid": qid, "code": code, "detail": detail})

    expected = _expected_markdown_questions(ir, sort_mode, answers)
    if len(expected) != len(reparsed):
        issue("document", "question_count", f"expected {len(expected)} questions, found {len(reparsed)}")

    for expected_question, observed in zip(expected, reparsed):
        qid = expected_question["qid"]
        for field in ("type", "years", "section", "source_history"):
            expected_value = expected_question[field]
            observed_value = observed[field]
            if field == "years":
                expected_value = sorted(expected_value)
                observed_value = sorted(observed_value)
            if expected_value != observed_value:
                issue(qid, "question_metadata", f"{field} differs from immutable source")
        if _normal_shared_stem(expected_question.get("shared_stem")) != _normal_shared_stem(
            observed.get("shared_stem")
        ):
            issue(qid, "shared_stem_mismatch", "shared stem box differs from the immutable source")
        expected_lines = [
            _normal_body_line(line) for line in expected_question["body_lines"]
        ]
        observed_lines = [_normal_body_line(line) for line in observed["body_lines"]]
        missing_pool = list(observed_lines)
        missing = []
        for line in expected_lines:
            if line in missing_pool:
                missing_pool.remove(line)
            else:
                missing.append(line)
        added_pool = list(expected_lines)
        added = []
        for line in observed_lines:
            if line in added_pool:
                added_pool.remove(line)
            else:
                added.append(line)
        if missing:
            issue(qid, "question_text_loss", f"missing immutable lines: {missing}")
        if added:
            issue(qid, "question_text_added", f"unexpected question lines: {added}")
        if not missing and not added and expected_lines != observed_lines:
            issue(qid, "question_text_order", "immutable question body line order changed")

    expected_by_signature = {}
    for question in expected:
        expected_by_signature.setdefault(_issue_signature(question), []).append(question["qid"])
    observed_order = []
    for question in reparsed:
        matches = expected_by_signature.get(_issue_signature(question), [])
        observed_order.append(matches[0] if len(matches) == 1 else None)
    expected_order = [question["qid"] for question in expected]
    if all(qid is not None for qid in observed_order) and observed_order != expected_order:
        issue("document", "question_order", f"expected order {expected_order}, found {observed_order}")

    expected_images = sum(
        line.startswith("![[") for question in expected for line in question["body_lines"]
    )
    observed_images = sum(
        line.startswith("![[") for question in reparsed for line in question["body_lines"]
    )
    if expected_images != observed_images:
        issue("document", "image_count", f"expected {expected_images} images, found {observed_images}")
    return issues


def run_qc(ir: dict, answers: dict, markdown: str, sort_mode: str, indications=None) -> dict:
    """Return one compact deterministic report for a rendered question bank."""
    validation_issues = validate_answers(ir, answers)
    context = None
    try:
        _require_photo_review(ir)
        context = _shared_photo_context(ir)
        comparable = _flatten_shared_markdown(markdown, ir, sort_mode, context) if context else markdown
    except (SkillInputError, KeyError, ValueError) as error:
        comparable = markdown
        validation_issues.append({"qid": "document", "code": getattr(error, "code", "grouping_drift"), "detail": str(error)})
    try:
        reparsed = parse_markdown_questions(comparable)
    except SkillInputError as error:
        reparsed = []
        validation_issues.append({"qid": "document", "code": error.code, "detail": str(error)})
    try:
        expected = _expected_markdown_questions(ir, sort_mode, answers)
    except (AttributeError, KeyError, TypeError, SkillInputError) as error:
        expected = []
        validation_issues.append(
            {"qid": "document", "code": "invalid_structure", "detail": str(error)}
        )
    issues = validation_issues + lint_markdown(comparable)
    try:
        issues.extend(compare_question_data(ir, reparsed, sort_mode, answers))
    except (AttributeError, KeyError, TypeError, SkillInputError) as error:
        issues.append({"qid": "document", "code": getattr(error, "code", "invalid_structure"), "detail": str(error)})
    canonical = ""
    if not validation_issues:
        try:
            canonical = render_markdown(ir, answers, sort_mode, indications=indications)
        except (AttributeError, KeyError, TypeError, SkillInputError) as error:
            issues.append(
                {"qid": "document", "code": "invalid_structure", "detail": str(error)}
            )
        else:
            if markdown != canonical:
                issues.append(
                    {
                        "qid": "document",
                        "code": "canonical_output_mismatch",
                        "detail": "Markdown differs from the canonical validated render",
                    }
                )
    try:
        work_images = [relative.as_posix() for relative in _work_image_relatives(ir)]
    except (AttributeError, SkillInputError) as error:
        issues.append({"qid": "document", "code": "image_path", "detail": str(error)})
        work_images = []
    work_root = ir.get("meta", {}).get("work_root", "") if isinstance(ir, dict) else ""
    work_root_text = str(Path(work_root).resolve()) if isinstance(work_root, str) and work_root else ""
    report = {
        "verdict": "OK" if not issues else "CHECK",
        "work_root": work_root_text,
        "work_images": work_images,
        "sort_mode": sort_mode,
        "min_year": MIN_YEAR,
        "digests": {
            "source_docx_sha256": ir.get("meta", {}).get("source_docx_sha256", "")
            if isinstance(ir, dict)
            else "",
            "ir_sha256": canonical_ir_digest(ir) if isinstance(ir, dict) and isinstance(ir.get("meta"), dict) else "",
            "answers_sha256": _object_digest(answers),
            "canonical_markdown_sha256": _sha256_bytes(canonical.encode("utf-8")),
            "output_markdown_sha256": _sha256_bytes(markdown.encode("utf-8")),
        },
        "counts": {
            "ir_questions": len(expected),
            "md_questions": len(reparsed),
            "images_ir": sum(
                line.startswith("![[") for question in expected for line in question["body_lines"]
            ),
            "images_md": sum(
                line.startswith("![[") for question in reparsed for line in question["body_lines"]
            ),
            "shared_stems_ir": sum(1 for question in expected if question.get("shared_stem")),
            "shared_stems_md": sum(1 for question in reparsed if question.get("shared_stem")),
        },
        "issues": issues,
    }
    if indications is not None:
        report["annotations"] = _indication_module().annotation_report(indications)
    if context is not None:
        units = _photo_units(ir, sort_mode, context)
        report["shared_photos"] = {"manifest_sha256": _object_digest(context["manifest"]),
                                   "parents": len(units), "grouped_parents": sum(u["grouped"] for u in units),
                                   "leaf_questions": len(expected),
                                   "displayed_images": len(re.findall(r"!\[\[", markdown)),
                                   "display_width": 400}
    return report


def _is_broad_cleanup_path(path: Path) -> bool:
    """Reject filesystem anchors, user profiles, and paths too shallow for pipeline data."""
    resolved = path.resolve()
    return (
        resolved == Path(resolved.anchor)
        or resolved == Path.home().resolve()
        or len(resolved.parts) < 4
    )


def _augment_qc_report(
    report: dict,
    ir: dict,
    answers: dict,
    questions_path: Path,
    answers_path: Path,
    output_path: Path,
    report_path: Path | None,
    indications=None,
) -> dict:
    """Bind an in-memory QC result to the exact on-disk pipeline artifacts."""
    canonical = (
        render_markdown(ir, answers, report["sort_mode"], indications=indications)
        if report.get("verdict") == "OK"
        else ""
    )
    work_root = Path(ir["meta"]["work_root"])
    image_digests = {}
    if ir.get("meta", {}).get("shared_photos"):
        try:
            report["shared_photo_sidecar"] = _verify_shared_sidecar(output_path, ir, report["sort_mode"])
        except (SkillInputError, OSError) as error:
            report["issues"].append({"qid": "document", "code": "grouping_drift", "detail": str(error)})
    for relative in _work_image_relatives(ir):
        source = work_root / relative
        if not source.is_file():
            report["issues"].append(
                {
                    "qid": "document",
                    "code": "image_path",
                    "detail": f"Missing referenced work image: {relative}",
                }
            )
            continue
        _assert_physical_containment(work_root / "동봉 이미지", source)
        image_digests[relative.as_posix()] = _sha256_file(source)
        if indications is not None or ir.get("meta", {}).get("shared_photos"):
            final_image = output_path.parent / relative
            if not final_image.is_file():
                report["issues"].append({"qid": "document", "code": "image_path",
                                         "detail": f"Missing final original image: {relative}"})
            else:
                _assert_physical_containment(output_path.parent / "동봉 이미지", final_image)
                if _sha256_file(final_image) != image_digests[relative.as_posix()]:
                    report["issues"].append({"qid": "document", "code": "image_digest_mismatch",
                                             "detail": f"Final original image differs from IR attachment: {relative}"})
    if report["issues"]:
        report["verdict"] = "CHECK"
    report["output_md"] = str(output_path.resolve())
    report["paths"] = {
        "source_docx": str(Path(ir["meta"]["source_docx"]).resolve()),
        "questions_json": str(questions_path.resolve()),
        "answers_json": str(answers_path.resolve()),
        "output_md": str(output_path.resolve()),
        "qc_report": str(report_path.resolve()) if report_path is not None else "",
    }
    report["work_image_digests"] = image_digests
    report["digests"].update(
        {
            "source_docx_sha256": ir["meta"]["source_docx_sha256"],
            "ir_sha256": canonical_ir_digest(ir),
            "answers_sha256": _object_digest(answers),
            "canonical_markdown_sha256": _sha256_bytes(canonical.encode("utf-8")),
            "output_markdown_sha256": _sha256_file(output_path),
            "questions_file_sha256": _sha256_file(questions_path),
            "answers_file_sha256": _sha256_file(answers_path),
        }
    )
    return report


def _require_digest(digests: dict, key: str) -> str:
    value = digests.get(key) if isinstance(digests, dict) else None
    if not isinstance(value, str) or not re.fullmatch(r"[0-9a-f]{64}", value):
        raise SkillInputError(f"QC report has invalid digest: {key}", "invalid_qc_report")
    return value


def _prevalidate_cleanup(
    work_dir: Path, report: dict, qc_report_path: Path | None
) -> tuple[Path, list[Path], list[Path]]:
    """Build the complete deletion plan without unlinking any path."""
    if not isinstance(report, dict) or report.get("verdict") != "OK":
        raise SkillInputError("Cleanup requires an OK QC report.", "invalid_qc_report")
    recorded_root = report.get("work_root")
    if not isinstance(recorded_root, str) or not recorded_root:
        raise SkillInputError("QC report has no recorded work root.", "invalid_qc_report")
    target = Path(work_dir).resolve()
    root = Path(recorded_root).resolve()
    if _is_broad_cleanup_path(root) or _is_broad_cleanup_path(target):
        raise SkillInputError("Cleanup rejects root-like paths.")
    if target != root:
        raise SkillInputError("work-dir must exactly match the recorded work root.")
    if not target.is_dir():
        raise SkillInputError("work-dir must be an existing directory.")
    _assert_no_reparse_path(target)

    paths = report.get("paths")
    digests = report.get("digests")
    if not isinstance(paths, dict) or not isinstance(digests, dict):
        raise SkillInputError("QC report artifact bindings are missing.", "invalid_qc_report")
    questions_path = Path(paths.get("questions_json", "")).resolve()
    answers_path = Path(paths.get("answers_json", "")).resolve()
    output_path = Path(paths.get("output_md", "")).resolve()
    source_path = Path(paths.get("source_docx", "")).resolve()
    if questions_path != (target / "questions.json").resolve():
        raise SkillInputError("QC report questions path is not the work artifact.", "invalid_qc_report")
    if answers_path != (target / "answers.json").resolve():
        raise SkillInputError("QC report answers path is not the work artifact.", "invalid_qc_report")
    if not all(path.is_file() for path in (questions_path, answers_path, output_path, source_path)):
        raise SkillInputError("A QC-bound artifact is missing.", "artifact_missing")
    for path in (questions_path, answers_path, output_path, source_path):
        _assert_no_reparse_path(path)

    if qc_report_path is None:
        raise SkillInputError("Cleanup requires its report path.", "invalid_qc_report")
    report_path = Path(qc_report_path).resolve()
    if report_path.parent != target or not report_path.is_file() or _is_reparse_point(report_path):
        raise SkillInputError("QC report must be a direct work artifact.", "invalid_qc_report")
    if paths.get("qc_report") != str(report_path):
        raise SkillInputError("QC report path binding does not match.", "invalid_qc_report")

    if _sha256_file(questions_path) != _require_digest(digests, "questions_file_sha256"):
        raise SkillInputError("questions.json changed after QC.", "questions_digest_mismatch")
    if _sha256_file(answers_path) != _require_digest(digests, "answers_file_sha256"):
        raise SkillInputError("answers.json changed after QC.", "answers_digest_mismatch")
    if _sha256_file(output_path) != _require_digest(digests, "output_markdown_sha256"):
        raise SkillInputError("Output Markdown changed after QC.", "output_digest_mismatch")
    if _sha256_file(source_path) != _require_digest(digests, "source_docx_sha256"):
        raise SkillInputError("Source DOCX changed after QC.", "source_digest_mismatch")

    ir = _load_json_object(questions_path)
    answers = _load_json_object(answers_path)
    verify_ir_provenance(ir)
    if canonical_ir_digest(ir) != _require_digest(digests, "ir_sha256"):
        raise SkillInputError("Canonical IR changed after QC.", "ir_digest_mismatch")
    if _object_digest(answers) != _require_digest(digests, "answers_sha256"):
        raise SkillInputError("Answer content changed after QC.", "answers_digest_mismatch")
    sort_mode = report.get("sort_mode")
    # cleanup은 QC가 기록한 필터로 되돌려 재렌더해야 다이제스트가 일치한다.
    global MIN_YEAR
    MIN_YEAR = report.get("min_year")
    if ir.get("meta", {}).get("shared_photos"):
        bound = report.get("shared_photo_sidecar", {})
        _verify_shared_sidecar(output_path, ir, sort_mode, expected_digest=_require_digest(bound, "sha256"))
    indications = None
    if "annotations" in report:
        bound = report["annotations"]
        if not isinstance(bound, dict) or bound.get("verdict") != "OK":
            raise SkillInputError("Invalid Indication QC binding.")
        manifest_path = Path(bound.get("manifest_path", ""))
        if manifest_path.resolve() != _durable_indications_path(output_path).resolve():
            raise SkillInputError("Indication manifest path binding mismatch.")
        if _sha256_file(manifest_path) != _require_digest(bound, "manifest_sha256"):
            raise SkillInputError("Indication manifest changed after QC.")
        indications = _load_indications(manifest_path, ir, final_root=output_path.parent)
        if _indication_module().annotation_report(indications) != bound:
            raise SkillInputError("Indication artifact bindings changed after QC.")
    elif _durable_indications_path(output_path).exists():
        raise SkillInputError("Indication QC binding is missing.")
    canonical = render_markdown(ir, answers, sort_mode, indications=indications)
    if _sha256_bytes(canonical.encode("utf-8")) != _require_digest(
        digests, "canonical_markdown_sha256"
    ):
        raise SkillInputError("Canonical output binding changed.", "canonical_digest_mismatch")
    markdown = output_path.read_text(encoding="utf-8")
    if run_qc(ir, answers, markdown, sort_mode, indications=indications)["verdict"] != "OK":
        raise SkillInputError("Output no longer passes deterministic QC.", "qc_recheck_failed")

    reported_images = report.get("work_images")
    image_digests = report.get("work_image_digests")
    if not isinstance(reported_images, list) or not isinstance(image_digests, dict):
        raise SkillInputError("QC image bindings are malformed.", "invalid_qc_report")
    expected_images = [relative.as_posix() for relative in _work_image_relatives(ir)]
    if reported_images != expected_images or set(image_digests) != set(expected_images):
        raise SkillInputError("QC image bindings do not match the IR.", "invalid_qc_report")

    image_deletions = []
    for value in reported_images:
        relative = _work_image_relative(value)
        source = target / relative
        final_image = output_path.parent / relative
        if not source.is_file() or not final_image.is_file():
            raise SkillInputError(f"A QC-bound image is missing: {value}", "artifact_missing")
        _assert_physical_containment(target / "동봉 이미지", source)
        _assert_physical_containment(output_path.parent / "동봉 이미지", final_image)
        expected_digest = _require_digest(image_digests, value)
        if _sha256_file(source) != expected_digest or _sha256_file(final_image) != expected_digest:
            raise SkillInputError(f"Image digest changed after QC: {value}", "image_digest_mismatch")
        if source.resolve() != final_image.resolve():
            image_deletions.append(source)

    json_deletions = [questions_path, answers_path]
    parse_report = target / "parse_report.json"
    if parse_report.exists():
        if not parse_report.is_file() or _is_reparse_point(parse_report):
            raise SkillInputError("Parse report path is unsafe.", "reparse_point")
        json_deletions.append(parse_report)
    json_deletions.append(report_path)
    if indications is not None:
        retained = {Path(item["path"]).resolve() for item in indications["assets"]}
        retained.add(indications["manifest_path"].resolve())
        if retained.intersection(path.resolve() for path in json_deletions + image_deletions):
            raise SkillInputError("Cleanup would delete a durable Indication artifact.")
    return target, json_deletions, image_deletions


def _cleanup_work_dir(
    work_dir: Path, report: dict, qc_report_path: Path | None = None
) -> list[str]:
    target, json_deletions, image_deletions = _prevalidate_cleanup(
        work_dir, report, qc_report_path
    )
    removed = []
    for candidate in image_deletions + json_deletions:
        candidate.unlink()
        removed.append(
            candidate.relative_to(target).as_posix()
            if candidate.is_relative_to(target)
            else str(candidate)
        )
    image_root = target / "동봉 이미지"
    if image_root.is_dir() and not _is_reparse_point(image_root):
        directories = sorted(
            [path for path in image_root.rglob("*") if path.is_dir() and not _is_reparse_point(path)],
            key=lambda path: len(path.parts),
            reverse=True,
        )
        for directory in directories + [image_root]:
            try:
                directory.rmdir()
            except OSError:
                pass
    return removed


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser()
    subparsers = parser.add_subparsers(dest="command", required=True)
    parse_parser = subparsers.add_parser("parse")
    parse_parser.add_argument("--docx", required=True, type=Path)
    parse_parser.add_argument("--work-dir", required=True, type=Path)
    validate_parser = subparsers.add_parser("validate-answers")
    validate_parser.add_argument("--questions", required=True, type=Path)
    validate_parser.add_argument("--answers", required=True, type=Path)
    validate_parser.add_argument("--min-year", type=int, default=None)
    emit_parser = subparsers.add_parser("emit")
    emit_parser.add_argument("--questions", required=True, type=Path)
    emit_parser.add_argument("--answers", required=True, type=Path)
    emit_parser.add_argument("--out", required=True, type=Path)
    emit_parser.add_argument("--sort", choices=("word", "year-desc"), default="year-desc")
    emit_parser.add_argument("--min-year", type=int, default=None)
    emit_parser.add_argument("--indications", type=Path)
    qc_parser = subparsers.add_parser("qc")
    qc_parser.add_argument("--questions", required=True, type=Path)
    qc_parser.add_argument("--answers", required=True, type=Path)
    qc_parser.add_argument("--md", required=True, type=Path)
    qc_parser.add_argument("--sort", choices=("word", "year-desc"), default="year-desc")
    qc_parser.add_argument("--min-year", type=int, default=None)
    qc_parser.add_argument("--report", type=Path)
    qc_parser.add_argument("--indications", type=Path)
    cleanup_parser = subparsers.add_parser("cleanup")
    cleanup_parser.add_argument("--work-dir", required=True, type=Path)
    cleanup_parser.add_argument("--qc-report", required=True, type=Path)
    to_word_parser = subparsers.add_parser("to-word")
    to_word_parser.add_argument("--md", required=True, type=Path)
    to_word_parser.add_argument("--out", required=True, type=Path)
    to_word_parser.add_argument("--title", default=None)
    args = parser.parse_args(argv)
    global MIN_YEAR
    MIN_YEAR = getattr(args, "min_year", None)

    try:
        if args.command == "parse":
            ir = parse_docx(args.docx, args.work_dir)
            parse_verdict = _load_json_object(Path(args.work_dir) / "parse_report.json")["verdict"]
            print(
                json.dumps(
                    {
                        "verdict": parse_verdict,
                        "questions": ir["meta"]["n_questions"],
                        "parse_report": str(
                            (Path(args.work_dir).resolve() / "parse_report.json")
                        ),
                    },
                    ensure_ascii=False,
                    separators=(",", ":"),
                )
            )
            return 0 if parse_verdict == "OK" else 1
        if args.command == "cleanup":
            removed = _cleanup_work_dir(
                args.work_dir, _load_json_object(args.qc_report), args.qc_report
            )
            print(json.dumps({"verdict": "OK", "removed": removed}, ensure_ascii=False, separators=(",", ":")))
            return 0
        if args.command == "to-word":
            markdown = args.md.read_text(encoding="utf-8")
            title = args.title or args.md.stem
            result = build_word_from_markdown(markdown, args.md, args.out, title)
            print(
                json.dumps(
                    {"output": str(Path(args.out).resolve()), **result},
                    ensure_ascii=False,
                    separators=(",", ":"),
                )
            )
            return 0 if result["verdict"] == "OK" else 1
        ir = _load_json_object(args.questions)
        answers = _load_json_object(args.answers)
        verify_ir_provenance(ir)
        _require_photo_review(ir)

        if args.command == "qc":
            markdown = args.md.read_text(encoding="utf-8")
            indications = _final_indications(args.indications, ir, args.md) if args.indications is not None else None
            if indications is None and _durable_indications_path(args.md).exists():
                raise SkillInputError("Indication manifest is required for annotated-bank QC.")
            report = run_qc(ir, answers, markdown, args.sort, indications=indications)
            report = _augment_qc_report(
                report,
                ir,
                answers,
                args.questions,
                args.answers,
                args.md,
                args.report,
                indications=indications,
            )
            if args.report:
                write_json(args.report, report)
            print(json.dumps(report, ensure_ascii=False, separators=(",", ":")))
            return 0 if report["verdict"] == "OK" else 1

        issues = validate_answers(ir, answers)
        if issues:
            print(json.dumps({"verdict": "CHECK", "issues": issues}, ensure_ascii=False, separators=(",", ":")))
            return 1
        if args.command == "emit":
            output = emit_markdown(ir, answers, args.out, args.sort, indications=args.indications)
            print(
                json.dumps(
                    {"verdict": "OK", "output": str(output.resolve())},
                    ensure_ascii=False,
                    separators=(",", ":"),
                )
            )
            return 0
        print(json.dumps({"verdict": "OK", "issues": []}, ensure_ascii=False, separators=(",", ":")))
        return 0
    except (SkillInputError, OSError, UnicodeError) as error:
        code = error.code if isinstance(error, SkillInputError) else "input"
        print(
            json.dumps(
                {
                    "verdict": "CHECK",
                    "issues": [
                        {"qid": "document", "code": code, "detail": str(error)}
                    ],
                },
                ensure_ascii=False,
                separators=(",", ":"),
            )
        )
        return 1




def _font_size(paragraph) -> float:
    sizes = [run.font.size.pt for run in paragraph.runs if run.font.size is not None]
    return max(sizes, default=0)


def _is_bold(paragraph) -> bool:
    return any(run.bold for run in paragraph.runs)


def _is_unindented(paragraph) -> bool:
    indent = paragraph.paragraph_format.left_indent
    return indent is None or indent.pt == 0


def _subtitle_entries(paragraphs) -> list[list[str]]:
    for paragraph in paragraphs:
        if paragraph.alignment != WD_ALIGN_PARAGRAPH.CENTER:
            continue
        if not 11 <= _font_size(paragraph) <= 14:
            continue
        entries = _split_subtitle_entries(paragraph.text)
        if entries:
            return entries
    return []


def _split_subtitle_entries(text: str) -> list[list[str]]:
    """Split a subtitle line into <topic>/<professor> pairs.

    Split spaced separators only when each piece has a professor terminator.
    Preserve internal topic separators and partially qualified headings intact.
    """
    if "교수님)" not in text:
        return []
    if not text.strip().endswith("교수님)"):
        return [[text.strip(), ""]]
    parts = text.split(" · ")
    if len(parts) > 1 and not all(part.strip().endswith("교수님)") for part in parts):
        if text.count("교수님)") > 1:
            return [[text.strip(), ""]]
        parts = [text]
    elif len(parts) == 1:
        parts = [text]
    entries = []
    for chunk in parts:
        entry = chunk.strip().removesuffix("교수님)").strip()
        if not entry:
            continue
        topic, separator, professor = entry.rpartition("(")
        if not separator or not topic.strip() or not professor.strip():
            return []
        entries.append([topic.strip(), professor.strip()])
    return entries


def _document_title(paragraphs) -> tuple[str, str]:
    for paragraph in paragraphs:
        if paragraph.alignment != WD_ALIGN_PARAGRAPH.CENTER or _font_size(paragraph) != 16:
            continue
        match = TITLE.match(paragraph.text.strip())
        if match:
            return match.group(1), match.group(2)
    return "", ""


def _merged_choice_lines(year_match, logical_lines: list[str], in_merge_zone: bool) -> list[str]:
    """Rewrite one indented '[25] ③ …' merged-choice line into plain body text.

    The Word format tags a choice that only some years' 복기 carried with a leading year
    bracket. That prefix is provenance metadata, not a new question, so it is moved out
    of the line's head. Inside a '※ 선지 통합' block the tagged line is demoted to an
    annotation, because its marker repeats a marker the question already owns and a
    duplicate marker would break the answer contract. Outside such a block the tagged
    lines are the question's only choices, so the marker stays at the start.
    """
    label = "·".join(f"{_year_label(_year_value(year))}년" for year in year_match.group(1).split(","))
    rest = year_match.group(2)
    head = f"· {label} 복기: {rest}" if in_merge_zone else f"{rest} ({label} 복기)"
    return [head, *logical_lines[1:]]


def _section_values(text: str, topic_profs: list[list[str]]) -> tuple[str, str]:
    if " — " in text:
        topic, current = text.split(" — ", 1)
        return topic, current
    for topic, professor in topic_profs:
        if text == topic:
            return topic, professor
    return text, ""


def _image_suffix(content_type: str) -> str:
    suffix = {
        "image/png": ".png",
        "image/jpeg": ".jpg",
        "image/gif": ".gif",
        "image/bmp": ".bmp",
        "image/tiff": ".tiff",
        "image/svg+xml": ".svg",
        "image/x-emf": ".emf",
        "image/x-wmf": ".wmf",
    }.get(content_type)
    if suffix is None:
        raise SkillInputError(
            f"Unsupported image content type: {content_type}",
            "unsupported_image",
        )
    return suffix


def _source_suffixes(stem: str) -> tuple[str, list[int], list[str]]:
    suffixes = []
    while True:
        page_match = PAGE_SUFFIX.search(stem)
        if page_match:
            pages = []
            for item in page_match.group(1).split(","):
                endpoints = [int(value.strip()) for value in item.split("~")]
                if len(endpoints) == 1:
                    pages.append(endpoints[0])
                else:
                    pages.extend(range(endpoints[0], endpoints[1] + 1))
            suffixes.append(("pages", pages))
            stem = stem[: page_match.start()].rstrip()
            continue
        author_match = AUTHOR_SUFFIX.search(stem)
        if author_match:
            suffixes.append(
                ("authors", [author.strip() for author in author_match.group(1).split(",")])
            )
            stem = stem[: author_match.start()].rstrip()
            continue
        break

    pages = []
    authors = []
    for kind, values in reversed(suffixes):
        if kind == "pages":
            pages.extend(values)
        else:
            authors.extend(values)
    return stem, list(dict.fromkeys(pages)), authors


def _append_paragraph_body(paragraph, body: list[dict], document, image_dir: Path, image_number: int, prefix: str = "base") -> int:
    text_buffer = ""

    def flush_text() -> None:
        nonlocal text_buffer
        if text_buffer:
            body.append({"kind": "text", "text": text_buffer})
            text_buffer = ""

    for run in paragraph.runs:
        for child in run._r:
            if child.tag.endswith("}t"):
                text_buffer += child.text or ""
            elif child.tag.endswith("}tab"):
                text_buffer += "\t"
            elif child.tag.endswith("}br"):
                flush_text()
            elif child.tag.endswith("}drawing"):
                flush_text()
                for blip in child.xpath(".//a:blip"):
                    relation_id = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                    if not relation_id:
                        continue
                    image_part = document.part.related_parts[relation_id]
                    image_number += 1
                    filename = f"{prefix}_{image_number:03d}{_image_suffix(image_part.content_type)}"
                    image_dir.mkdir(parents=True, exist_ok=True)
                    (image_dir / filename).write_bytes(image_part.blob)
                    body.append({"kind": "image", "path": f"동봉 이미지/{filename}"})
    flush_text()
    return image_number


def _failure_parse_report(source_path: Path, error: SkillInputError) -> dict:
    source_digest = ""
    if source_path.is_file():
        try:
            source_digest = _sha256_file(source_path)
        except SkillInputError:
            pass
    report = {
        "verdict": "CHECK",
        "counts": {"sections": 0, "questions": 0, "images": 0},
        "uncertain_qids": [],
        "warnings": [],
        "malformed_candidates": [],
        "fatal_reasons": [{"code": error.code, "detail": str(error)}],
        "source_docx": str(source_path.resolve()),
        "source_docx_sha256": source_digest,
        "ir_sha256": "",
    }
    for field in ("counts", "uncertain_qids", "warnings", "malformed_candidates"):
        if field in error.report_context:
            report[field] = error.report_context[field]
    return report


def _write_parse_report_if_safe(work_root: Path, report: dict) -> bool:
    """Write only the fixed report path when the requested root is deliberately narrow."""
    try:
        if _is_broad_cleanup_path(work_root):
            return False
        work_root.mkdir(parents=True, exist_ok=True)
        _assert_no_reparse_path(work_root)
        write_json(work_root / "parse_report.json", report)
        return True
    except (OSError, SkillInputError):
        return False


def _image_prefix(source_path: Path) -> str:
    """이미지 파일 접두어 — 원본 docx 이름에서 만든다.

    볼트에서는 여러 챕터의 산출물이 같은 `동봉 이미지/` 폴더를 공유하므로, 고정 접두어를
    쓰면 다음 챕터가 앞 챕터의 그림을 덮어쓴다.
    """
    stem = re.sub(r'[\/:*?"<>|]', "_", source_path.stem).strip().strip(".")
    return stem or "base"


def _is_statement_box(table_element) -> bool:
    return any(
        caption.get(qn("w:val")) == "YamaStatementBox"
        for caption in table_element.xpath("./w:tblPr/w:tblCaption")
    )


def _shared_stem_boxes(document) -> tuple[dict[int, dict], list[str]]:
    """Bind each 공통지문 table to the question paragraph rendered right below it.

    ``document.paragraphs`` skips table content, so the boxes are invisible to the
    main paragraph walk. The Word builder repeats one box per dependent question,
    which makes "the next paragraph" the whole binding rule.
    """
    boxes: dict[int, dict] = {}
    warnings: list[str] = []
    pending = None
    paragraph_number = 0
    for child in document.element.body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "tbl":
            if _is_statement_box(child):
                continue
            lines = [
                text.strip()
                for row in Table(child, document).rows
                for cell in row.cells
                for paragraph in cell.paragraphs
                for text in paragraph.text.splitlines()
                if text.strip()
            ]
            if lines and lines[0].startswith(SHARED_STEM_LABEL):
                if child.xpath(".//a:blip"):
                    raise SkillInputError(
                        "A shared-stem table contains images that the text-box IR cannot preserve.",
                        "shared_stem_image",
                    )
                pending = {"label": lines[0], "lines": lines[1:]}
            elif not child.xpath(".//a:blip"):
                warnings.append("a table without a 공통지문 label was ignored")
                pending = None
            continue
        if tag != "p":
            continue
        paragraph_number += 1
        if pending is None or not Paragraph(child, document).text.strip():
            continue
        boxes[paragraph_number] = pending
        pending = None
    if pending is not None:
        warnings.append("a 공통지문 box has no question below it")
    return boxes, warnings


def _body_paragraphs(document):
    """Keep root paragraph numbers stable for shared-stem bindings and reports."""
    paragraph_number = 0
    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            paragraph_number += 1
            yield paragraph_number, Paragraph(child, document), False
        elif child.tag == qn("w:tbl") and (
            child.xpath(".//a:blip") or _is_statement_box(child)
        ):
            for paragraph in _table_paragraphs(Table(child, document)):
                yield paragraph_number, paragraph, True


def _parse_reviewed_photo_word(source_path, work_root, envelope):
    core = _shared_photo_module()
    payload = envelope["payload"]
    word_qc = payload.get("word_qc", {})
    word_measurement = word_qc.get("word", {})
    if (word_qc.get("verdict") != "OK" or word_measurement.get("status") != "OK"
            or word_measurement.get("spans_pages") != []):
        raise SkillInputError("Photo Word has no successful bound Word pagination QC.", "word_qc_required")
    errors = _photo_word_module().audit_word_payload(source_path, payload, envelope["manifest"])
    if errors:
        raise SkillInputError(f"Word source reconstruction failed: {errors}", "grouping_drift")
    records = payload.get("word_questions", [])
    original = payload.get("questions", [])
    if (not records or not {q["id"] for q in original} <= {r["id"] for r in records}
            or len({r["id"] for r in records}) != len(records)):
        raise SkillInputError("Embedded Word source-question coverage is incomplete.", "grouping_drift")
    sections, by_section = [], {}
    generic = {q["id"]: q for q in original}
    document = Document(source_path)
    bookmark_order = {node.get(qn("w:name")): i for i, node in
                      enumerate(document.element.body.iter(qn("w:bookmarkStart")))}
    bookmark_sections, bookmark_section_positions, current_heading, heading_position = {}, {}, "", -1
    for position, element in enumerate(document.element.body.iterchildren()):
        if element.tag == qn("w:p"):
            paragraph = Paragraph(element, document)
            if (paragraph.text.strip() and _is_bold(paragraph) and _is_unindented(paragraph)
                    and _font_size(paragraph) >= 12):
                current_heading = paragraph.text.strip()
                heading_position = position
        for node in element.iter(qn("w:bookmarkStart")):
            bookmark_sections[node.get(qn("w:name"))] = current_heading
            bookmark_section_positions[node.get(qn("w:name"))] = heading_position
    if any(record.get("bookmark") not in bookmark_order for record in records):
        raise SkillInputError("Source leaf bookmark is missing.", "grouping_drift")
    if any(record.get("source_section_heading", record.get("source_section")) != bookmark_sections[record["bookmark"]] for record in records):
        raise SkillInputError("Source section differs from the actual Word heading.", "grouping_drift")
    record_sections = {record["id"]: bookmark_section_positions[record["bookmark"]] for record in records}
    plan = core.grouping_plan(envelope["manifest"])
    for parent in plan["parents"]:
        if len({record_sections[qid] for qid in parent["question_ids"]}) != 1:
            raise SkillInputError("Word photo group crosses actual Word sections. Rebuild its manifest.", "grouping_drift")
    actual_parent_ids = {parent["id"] for parent in payload.get("word_parents", [])}
    if any(len(parent["question_ids"]) > 1 and parent["id"] not in actual_parent_ids for parent in plan["parents"]):
        raise SkillInputError("Word has no common-photo parent required by its manifest.", "grouping_drift")
    displayed_records = sorted(records, key=lambda r: bookmark_order[r["bookmark"]])
    with tempfile.TemporaryDirectory(prefix=".yama-reviewed-parse-", dir=work_root) as stage_name:
        stage = Path(stage_name)
        extracted = core.extract_docx_images(source_path, stage / "동봉 이미지" / _image_prefix(source_path))
        image_paths = {name: Path(path).relative_to(stage).as_posix() for name, path in extracted.items()}
        errors = core.validate_manifest(envelope["manifest"], questions=original,
                                        image_root=extracted, require_complete=True)
        if errors:
            raise SkillInputError(f"Embedded review changed: {errors}", "grouping_drift")
        # Stable IDs preserve identity; --sort word follows the actual XML bookmark order.
        for order, record in enumerate(displayed_records):
            source = generic.get(record["id"], {"id": record["id"], "section": record.get("source_section", ""), "images": []})
            section_name = record.get("source_section", source["section"])
            section_key = (source["section"], bookmark_section_positions[record["bookmark"]])
            if section_key not in by_section:
                section = {"kind": "main", "topic": section_name.removeprefix("## "),
                           "source_heading": bookmark_sections[record["bookmark"]],
                           "current": "", "questions": []}
                by_section[section_key] = section
                sections.append(section)
            q = {"qid": source["id"], "word_order": order, "years": record["years"],
                 "pages": record.get("pages", []), "authors": record.get("authors", []),
                 "stem": record["stem"], "body": []}
            if "source_order" in record:
                q["source_order"] = record["source_order"]
            history = record.get("source_history", "")
            if history:
                q["source_history"] = re.sub(r"^※\s*출제 이력:\s*", "", history)
            if record.get("shared_stem"):
                q["shared_stem"] = record["shared_stem"]
            elif record.get("context_box"):
                context_box = record["context_box"]
                q["shared_stem"] = {"label": context_box.get("label", "공통지문"),
                                    "lines": context_box.get("text", "").splitlines()}
            source_body = copy.deepcopy(record.get("source_body", []))
            extras = record.get("extra_choices", [])
            if extras:
                source_body.append("※ 선지 통합 — 아래는 다른 연도 복기에서만 등장한 선지")
                for year, value in extras:
                    label = _year_label(year)
                    if re.search(r"!\[\[", value):
                        source_body.extend([f"[{label}년 복기 이미지]", value])
                    else:
                        source_body.append(f"[{label}] {value}")
            source_images = {image.get("original_reference", image["path"]): image["path"] for image in source["images"]}
            for item in source_body:
                if isinstance(item, dict):
                    if item["kind"] == "image":
                        q["body"].append({"kind": "image", "path": image_paths[item["path"]]})
                    else:
                        q["body"].append(copy.deepcopy(item))
                    continue
                # Images can be interleaved with source prose on the same physical line.
                position = 0
                for match in re.finditer(r"!\[\[([^|\]]+)(?:\|[^\]]*)?\]\]", item):
                    if item[position:match.start()].strip():
                        q["body"].append({"kind": "text", "text": item[position:match.start()].strip()})
                    original_path = source_images.get(match.group(1), match.group(1))
                    q["body"].append({"kind": "image", "path": image_paths[original_path]})
                    position = match.end()
                if item[position:].strip():
                    q["body"].append({"kind": "text", "text": item[position:].strip()})
            q["type"], q["type_uncertain"] = guess_type(q["stem"], q["body"])
            if record.get("type") in VALID_TYPES:
                q["type"] = record["type"]
                q["type_uncertain"] = record.get("type_uncertain", False)
            by_section[section_key]["questions"].append(q)
        result = {"meta": {"source_docx": str(source_path.resolve()), "work_root": str(work_root),
                            "subject": "", "exam": "", "topics": [s["topic"] for s in sections], "topic_profs": [],
                            "editor_notes": [], "n_questions": len(records),
                            "shared_photos": {"manifest": envelope["manifest"], "payload": payload,
                                              "image_paths": image_paths}}, "sections": sections}
        _bind_ir_provenance(result, source_path)
        # Validate full occurrence mapping before committing any parse artifacts.
        context = {**result["meta"]["shared_photos"], "plan": core.grouping_plan(envelope["manifest"])}
        for section in sections:
            for q in section["questions"]:
                _photo_memberships(context, q)
        report = {"verdict": "OK", "counts": {"sections": len(sections), "questions": len(records),
                    "images": sum(len(q["images"]) for q in original),
                    "shared_stems": sum(bool(q.get("shared_stem")) for s in sections for q in s["questions"]),
                    "photo_parents": len(context["plan"]["parents"])},
                  "uncertain_qids": [q["qid"] for s in sections for q in s["questions"] if q["type_uncertain"]],
                  "warnings": [], "editor_notes": [], "question_editor_notes": [],
                  "malformed_candidates": [], "fatal_reasons": [],
                  "source_docx": result["meta"]["source_docx"],
                  "source_docx_sha256": result["meta"]["source_docx_sha256"], "ir_sha256": result["meta"]["ir_sha256"]}
        for relative in image_paths.values():
            target = work_root / relative
            _assert_no_reparse_path(target)
            target.parent.mkdir(parents=True, exist_ok=True)
            if target.exists() and _sha256_file(target) != _sha256_file(stage / relative):
                raise SkillInputError(f"Original alias collision: {relative}", "image_collision")
            shutil.copyfile(stage / relative, target)
        write_json(work_root / "questions.json", result)
        write_json(work_root / "parse_report.json", report)
        return result


def parse_docx(docx_path: Path, work_dir: Path) -> dict:
    source_path = Path(docx_path)
    image_prefix = _image_prefix(source_path)
    work_root = Path(work_dir).resolve()
    try:
        if source_path.suffix.lower() != ".docx" or not source_path.is_file():
            raise SkillInputError("Input must be an existing DOCX file.")
        if _is_broad_cleanup_path(work_root):
            raise SkillInputError("Work directory is too broad for pipeline artifacts.")
        work_root.mkdir(parents=True, exist_ok=True)
        _assert_no_reparse_path(work_root)
        try:
            document = Document(source_path)
        except (OSError, PackageNotFoundError, zipfile.BadZipFile, KeyError, ValueError) as error:
            raise SkillInputError(f"Cannot parse DOCX package: {source_path}", "corrupt_docx") from error

        try:
            envelope = _shared_photo_module().read_docx_manifest(source_path)
            if envelope is not None:
                return _parse_reviewed_photo_word(source_path, work_root, envelope)
        except (ValueError, KeyError, TypeError) as error:
            raise SkillInputError(f"Shared-photo Word is invalid: {error}", "grouping_drift") from error

        subject, exam = _document_title(document.paragraphs)
        topic_profs = _subtitle_entries(document.paragraphs)
        topics = list(dict.fromkeys(topic for topic, _ in topic_profs))
        warnings = []
        if not subject or not exam:
            warnings.append("document title metadata was not recognized")
        if not topic_profs:
            warnings.append("topic/professor subtitle metadata was not recognized")
        shared_stem_boxes, shared_stem_warnings = _shared_stem_boxes(document)
        warnings.extend(shared_stem_warnings)
        bound_shared_stems = 0
        malformed_candidates = []
        editorial_headings: list[dict] = []
        editorial_notes: list[str] = []
        question_editor_notes: list[dict] = []
        in_editorial_block = False
        in_merge_zone = False
        sections: list[dict] = []
        current_section = None
        current_question = None
        image_number = 0
        word_order = 0

        with tempfile.TemporaryDirectory(prefix=".yama-parse-", dir=work_root) as stage_name:
            stage_root = Path(stage_name)
            image_dir = stage_root / "동봉 이미지"
            for paragraph_number, paragraph, in_table in _body_paragraphs(document):
                if in_table:
                    if current_question is None:
                        raise SkillInputError("An image table has no question above it.", "orphan_image_table")
                    image_number = _append_paragraph_body(
                        paragraph, current_question["body"], document, image_dir,
                        image_number, image_prefix,
                    )
                    continue
                text = paragraph.text
                logical_lines = text.splitlines() or [text]
                first_line = logical_lines[0]
                year_match = YEAR_PREFIX.match(first_line)
                is_question = bool(
                    year_match and _is_bold(paragraph) and _is_unindented(paragraph)
                )
                question_like = first_line.lstrip().startswith("[")
                if EDITORIAL_HEADING.match(first_line.strip()):
                    editorial_headings.append(
                        {"paragraph": paragraph_number, "text": first_line.strip()}
                    )
                    in_editorial_block = current_question is None
                    continue
                if in_editorial_block and not year_match and not _is_unindented(paragraph):
                    if first_line.strip():
                        editorial_notes.append(first_line.strip())
                    continue
                in_editorial_block = False
                if question_like and not year_match and _is_bold(paragraph) and _is_unindented(paragraph):
                    malformed_candidates.append(
                        {
                            "paragraph": paragraph_number,
                            "text": first_line,
                            "reason": "invalid year prefix",
                        }
                    )
                    continue
                if current_question is not None and not _is_unindented(paragraph):
                    history_match = SOURCE_HISTORY.match(first_line.strip())
                    if history_match:
                        current_question["source_history"] = history_match.group(1)
                        continue
                    note_match = EDITOR_NOTE.match(first_line)
                    if note_match:
                        question_editor_notes.append(
                            {"qid": current_question["qid"], "text": note_match.group(1)}
                        )
                        continue
                    if MERGE_NOTICE.search(first_line):
                        in_merge_zone = True
                if year_match and not is_question:
                    if current_question is None or _is_unindented(paragraph):
                        malformed_candidates.append(
                            {
                                "paragraph": paragraph_number,
                                "text": first_line,
                                "reason": "question prefix lacks required bold/unindented formatting",
                            }
                        )
                        continue
                    for line in _merged_choice_lines(
                        year_match, logical_lines, in_merge_zone
                    ):
                        if line:
                            current_question["body"].append(
                                {"kind": "text", "text": line}
                            )
                    continue
                is_section = (
                    bool(first_line)
                    and not year_match
                    and len(logical_lines) == 1
                    and _is_bold(paragraph)
                    and _is_unindented(paragraph)
                    and _font_size(paragraph) >= 12
                    and paragraph.alignment != WD_ALIGN_PARAGRAPH.CENTER
                )

                if is_section:
                    topic, current = _section_values(first_line, topic_profs)
                    current_section = {
                        "kind": "main",
                        "topic": topic,
                        "current": current,
                        "questions": [],
                    }
                    sections.append(current_section)
                    current_question = None
                    in_merge_zone = False
                    continue

                if is_question:
                    years = [_year_value(year) for year in year_match.group(1).split(",")]
                    stem, pages, authors = _source_suffixes(year_match.group(2))
                    if not stem:
                        raise SkillInputError("Question stem must not be empty.")
                    if current_section is None:
                        topic, current = topic_profs[0] if topic_profs else ["", ""]
                        current_section = {
                            "kind": "main",
                            "topic": topic,
                            "current": current,
                            "questions": [],
                        }
                        sections.append(current_section)
                    current_question = {
                        "qid": f"q{word_order + 1:03d}",
                        "word_order": word_order,
                        "years": years,
                        "pages": pages,
                        "authors": authors,
                        "type": "",
                        "type_uncertain": False,
                        "stem": stem,
                        "body": [],
                    }
                    shared_stem = shared_stem_boxes.pop(paragraph_number, None)
                    if shared_stem is not None:
                        current_question["shared_stem"] = shared_stem
                        bound_shared_stems += 1
                    for continuation in logical_lines[1:]:
                        if continuation:
                            current_question["body"].append(
                                {"kind": "text", "text": continuation}
                            )
                    current_section["questions"].append(current_question)
                    word_order += 1
                    in_merge_zone = False
                    continue

                if current_question is not None:
                    image_number = _append_paragraph_body(
                        paragraph,
                        current_question["body"],
                        document,
                        image_dir,
                        image_number,
                        image_prefix,
                    )

            if malformed_candidates:
                raise SkillInputError(
                    "DOCX contains malformed question-like candidates.",
                    "malformed_candidate",
                    {
                        "counts": {
                            "sections": len(sections),
                            "questions": word_order,
                            "images": image_number,
                        },
                        "uncertain_qids": [],
                        "warnings": warnings,
                        "malformed_candidates": malformed_candidates,
                    },
                )
            if word_order == 0:
                raise SkillInputError("DOCX contains no questions.")
            if shared_stem_boxes:
                warnings.append(
                    f"{len(shared_stem_boxes)} 공통지문 box(es) did not sit above a question"
                )

            for section in sections:
                for question in section["questions"]:
                    question["type"], question["type_uncertain"] = guess_type(
                        question["stem"], question["body"]
                    )

            result = {
                "meta": {
                    "source_docx": str(source_path.resolve()),
                    "work_root": str(work_root),
                    "subject": subject,
                    "exam": exam,
                    "topics": topics,
                    "topic_profs": topic_profs,
                    "editor_notes": editorial_notes,
                    "n_questions": word_order,
                },
                "sections": sections,
            }
            _bind_ir_provenance(result, source_path)
            uncertain_qids = [
                question["qid"]
                for section in sections
                for question in section["questions"]
                if question["type_uncertain"]
            ]
            report = {
                "verdict": "OK",
                "counts": {
                    "sections": len(sections),
                    "questions": word_order,
                    "images": image_number,
                    "shared_stems": bound_shared_stems,
                },
                "uncertain_qids": uncertain_qids,
                "warnings": warnings,
                "editor_notes": editorial_notes,
                "question_editor_notes": question_editor_notes,
                "malformed_candidates": malformed_candidates,
                "fatal_reasons": [],
                "source_docx": str(source_path.resolve()),
                "source_docx_sha256": result["meta"]["source_docx_sha256"],
                "ir_sha256": result["meta"]["ir_sha256"],
            }
            if image_number:
                report["verdict"] = "CHECK"
                report["fatal_reasons"] = [{"code": "photo_review_required", "detail":
                    "Legacy photograph Word requires inventory, reviewed grouping and a measured Word rebuild before explanations."}]
                inventory_questions = [{"id": q["qid"], "section": _section_heading(s),
                    "images": [{"path": item["path"], "body_index": i}
                               for i, item in enumerate(q["body"]) if item["kind"] == "image"],
                    "payload": {"source_question": q}} for s in sections for q in s["questions"]]
                try:
                    inventory = _shared_photo_module().prepare_manifest(inventory_questions,
                        result["meta"]["source_docx_sha256"], stage_root)
                    write_json(work_root / "shared-photos.inventory.json", inventory)
                except (OSError, ValueError) as error:
                    report["fatal_reasons"].append({"code": "photo_inventory_failed", "detail": str(error)})

            for staged_image in image_dir.rglob("*") if image_dir.is_dir() else []:
                if not staged_image.is_file():
                    continue
                relative = staged_image.relative_to(stage_root)
                target = work_root / relative
                target.parent.mkdir(parents=True, exist_ok=True)
                _assert_no_reparse_path(target.parent)
                shutil.copyfile(staged_image, target)
            write_json(stage_root / "questions.json", result)
            write_json(stage_root / "parse_report.json", report)
            os.replace(stage_root / "questions.json", work_root / "questions.json")
            os.replace(stage_root / "parse_report.json", work_root / "parse_report.json")
            return result
    except SkillInputError as error:
        _write_parse_report_if_safe(work_root, _failure_parse_report(source_path, error))
        raise
    except OSError as error:
        wrapped = SkillInputError(f"Cannot finalize parse artifacts: {error}")
        _write_parse_report_if_safe(work_root, _failure_parse_report(source_path, wrapped))
        raise wrapped from error


if __name__ == "__main__":
    sys.exit(main())
