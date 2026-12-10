import copy
import hashlib
import importlib.util
import json
import os
import shutil
import subprocess
import sys
from io import BytesIO
from pathlib import Path

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from PIL import Image


SCRIPT_PATH = (
    Path(__file__).resolve().parents[1] / "scripts" / "yama_word_obsidian.py"
)
SPEC = importlib.util.spec_from_file_location("yama_word_obsidian", SCRIPT_PATH)
assert SPEC is not None and SPEC.loader is not None
yama_word_obsidian = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(yama_word_obsidian)


@pytest.fixture(autouse=True)
def isolated_legacy_renderer_prerequisite(monkeypatch):
    """Keep pre-1.3.4 unit checks independent of the new Word review prerequisite.

    The shared-photo test module tests that prerequisite without this mock.
    Subprocess pipeline tests also execute the real gate.
    """
    monkeypatch.setattr(yama_word_obsidian, "_require_photo_review", lambda ir: None)


_png_fixture = BytesIO()
Image.new("RGBA", (1, 1), (255, 0, 0, 255)).save(_png_fixture, format="PNG")
PNG_1X1 = _png_fixture.getvalue()


def _canonical_json_digest(value):
    return hashlib.sha256(
        json.dumps(
            value,
            ensure_ascii=False,
            sort_keys=True,
            separators=(",", ":"),
        ).encode("utf-8")
    ).hexdigest()


def bind_test_ir(ir, source_path, work_root=None):
    """Bind a hand-built CLI fixture without relying on production digest helpers."""
    source_path.parent.mkdir(parents=True, exist_ok=True)
    if not source_path.exists():
        source_path.write_bytes(b"test source docx bytes")
    bound = copy.deepcopy(ir)
    meta = bound.setdefault("meta", {})
    meta["source_docx"] = str(source_path.resolve())
    if work_root is not None:
        meta["work_root"] = str(Path(work_root).resolve())
    meta["source_docx_sha256"] = hashlib.sha256(source_path.read_bytes()).hexdigest()
    meta.pop("ir_sha256", None)
    meta["ir_sha256"] = _canonical_json_digest(bound)
    return bound


def write_bound_questions(path, ir, source_path, work_root=None):
    bound = bind_test_ir(ir, source_path, work_root)
    path.write_text(json.dumps(bound, ensure_ascii=False), encoding="utf-8")
    return bound


def add_paragraph(document, text, *, bold=False, size=None, centered=False, indent=False):
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if centered else WD_ALIGN_PARAGRAPH.LEFT
    if indent:
        paragraph.paragraph_format.left_indent = Cm(0.4)
    run = paragraph.add_run(text)
    run.bold = bold
    if size is not None:
        run.font.size = Pt(size)
    return paragraph


def write_question_docx(
    path,
    *,
    include_questions=True,
    empty_stem=False,
    include_image=False,
    first_stem=None,
):
    document = Document()
    add_paragraph(document, "미생물학 1차 기출 야마", size=16, centered=True)
    add_paragraph(document, "멸균과 소독 (송창화 교수님)", size=12, centered=True)
    add_paragraph(document, "멸균과 소독 — 송창화", bold=True, size=13)
    if include_questions:
        first_stem = first_stem if first_stem is not None else "피부 소독에 적합한 것은?"
        if empty_stem:
            first_stem = ""
        add_paragraph(document, f"[25,23] {first_stem}", bold=True, size=12)
        add_paragraph(document, "① Chlorhexidine", indent=True)
        if include_image:
            image_path = path.parent / "pixel.png"
            image_path.write_bytes(PNG_1X1)
            image_paragraph = document.add_paragraph()
            image_paragraph.paragraph_format.left_indent = Cm(0.4)
            image_paragraph.add_run().add_picture(str(image_path))
        add_paragraph(document, "② Ethylene oxide", indent=True)
        add_paragraph(document, "[24] 고압증기멸균의 조건은?", bold=True, size=12)
        add_paragraph(document, "① 121℃", indent=True)
        add_paragraph(document, "② 60℃", indent=True)
    document.save(path)


def parse_fixture(tmp_path, **kwargs):
    docx_path = tmp_path / "questions.docx"
    write_question_docx(docx_path, **kwargs)
    return yama_word_obsidian.parse_docx(docx_path, tmp_path / "work")


def test_parse_docx_preserves_question_ir_and_writes_json(tmp_path):
    """Removing years, reordering questions, or splitting body items is a bug."""
    result = parse_fixture(tmp_path)

    section = result["sections"][0]
    qs = section["questions"]
    assert {
        key: value
        for key, value in result["meta"].items()
        if key not in {"source_docx_sha256", "ir_sha256"}
    } == {
        "source_docx": str((tmp_path / "questions.docx").resolve()),
        "work_root": str((tmp_path / "work").resolve()),
        "subject": "미생물학",
        "exam": "1차",
        "topics": ["멸균과 소독"],
        "topic_profs": [["멸균과 소독", "송창화"]],
        "editor_notes": [],
        "n_questions": 2,
    }
    assert result["meta"]["source_docx_sha256"] == hashlib.sha256(
        (tmp_path / "questions.docx").read_bytes()
    ).hexdigest()
    assert result["meta"]["ir_sha256"] == yama_word_obsidian.canonical_ir_digest(result)
    assert section["kind"] == "main"
    assert section["topic"] == "멸균과 소독"
    assert section["current"] == "송창화"
    assert [q["qid"] for q in qs] == ["q001", "q002"]
    assert qs[0]["years"] == [25, 23]
    assert qs[0]["stem"] == "피부 소독에 적합한 것은?"
    assert qs[0]["pages"] == []
    assert qs[0]["authors"] == []
    assert qs[0]["body"] == [
        {"kind": "text", "text": "① Chlorhexidine"},
        {"kind": "text", "text": "② Ethylene oxide"},
    ]
    assert [q["word_order"] for q in qs] == [0, 1]
    assert json.loads((tmp_path / "work" / "questions.json").read_text(encoding="utf-8")) == result
    assert json.loads((tmp_path / "work" / "parse_report.json").read_text(encoding="utf-8")) == {
        "verdict": "OK",
        "counts": {"sections": 1, "questions": 2, "images": 0, "shared_stems": 0},
        "uncertain_qids": [],
        "warnings": [],
        "editor_notes": [],
        "question_editor_notes": [],
        "malformed_candidates": [],
        "fatal_reasons": [],
        "source_docx": str((tmp_path / "questions.docx").resolve()),
        "source_docx_sha256": result["meta"]["source_docx_sha256"],
        "ir_sha256": result["meta"]["ir_sha256"],
    }


def test_parse_docx_keeps_an_embedded_image_at_its_body_position(tmp_path):
    """Dropping an image or moving it after text choices is a bug."""
    result = parse_fixture(tmp_path, include_image=True)

    body = result["sections"][0]["questions"][0]["body"]
    assert body[0] == {"kind": "text", "text": "① Chlorhexidine"}
    assert body[1] == {"kind": "image", "path": "동봉 이미지/questions_001.png"}
    assert body[2] == {"kind": "text", "text": "② Ethylene oxide"}
    assert (tmp_path / "work" / body[1]["path"]).is_file()


@pytest.mark.parametrize(
    ("suffix", "pages", "authors"),
    [
        ("(p.12, 14~15, 12)", [12, 14, 15], []),
        ("(출제: 백승화, 김철수)", [], ["백승화", "김철수"]),
        ("(p.12~14) (출제: 백승화, 김철수)", [12, 13, 14], ["백승화", "김철수"]),
        ("(출제: 백승화, 김철수) (p.12, 14~15)", [12, 14, 15], ["백승화", "김철수"]),
    ],
    ids=["page_only", "author_only", "page_then_author", "author_then_page"],
)
def test_parse_docx_moves_recognized_trailing_source_suffixes_to_question_fields(
    tmp_path, suffix, pages, authors
):
    """Leaving parser-owned page or author suffixes in the stem is a bug."""
    result = parse_fixture(
        tmp_path,
        first_stem=f"피부 소독에 적합한 것은? {suffix}",
    )

    question = result["sections"][0]["questions"][0]
    assert question["stem"] == "피부 소독에 적합한 것은?"
    assert question["pages"] == pages
    assert question["authors"] == authors


def test_guess_type_marks_unknown_question_as_genuinely_uncertain():
    """Treating an unclassified question as certain is a bug."""
    assert yama_word_obsidian.guess_type("무엇을 생각하는가?", []) == ("서술형", True)
    assert yama_word_obsidian.choice_marker("① 보기") == "①"
    assert yama_word_obsidian.choice_marker("plain text") is None


@pytest.mark.parametrize(
    ("line", "marker"),
    [
        ("① 첫째", "①"),
        ("1. 첫째", "1."),
        ("1) 첫째", "1)"),
        ("가) 첫째", "가)"),
        ("(1) 첫째", "(1)"),
    ],
)
def test_choice_marker_preserves_every_approved_marker_form(line, marker):
    """Rejecting or normalizing an approved Word marker loses immutable choice identity."""
    assert yama_word_obsidian.choice_marker(line) == marker


def test_guess_type_prioritizes_explicit_matching_language_over_generic_choices():
    """A matching prompt with marked rows must not be downgraded to generic objective."""
    body = [{"kind": "text", "text": "가) A — ① B"}]

    assert yama_word_obsidian.guess_type("다음을 연결하시오", body) == ("매칭형", False)


def test_parse_docx_splits_manual_breaks_into_ordered_body_records(tmp_path):
    """A Word manual line break must not create a self-invalidating multiline scalar."""
    path = tmp_path / "manual-break.docx"
    document = Document()
    add_paragraph(document, "미생물학 1차 기출 야마", size=16, centered=True)
    add_paragraph(document, "멸균과 소독 (송창화 교수님)", size=12, centered=True)
    add_paragraph(document, "멸균과 소독 — 송창화", bold=True, size=13)
    paragraph = document.add_paragraph()
    run = paragraph.add_run("[25] 첫 줄 질문")
    run.bold = True
    run.font.size = Pt(12)
    run.add_break()
    run.add_text("질문 안의 둘째 줄")
    body = document.add_paragraph()
    body.paragraph_format.left_indent = Cm(0.4)
    body_run = body.add_run("① 첫째 선지")
    body_run.add_break()
    body_run.add_text("선지 뒤 설명")
    document.save(path)

    result = yama_word_obsidian.parse_docx(path, tmp_path / "work")
    question = result["sections"][0]["questions"][0]

    assert question["stem"] == "첫 줄 질문"
    assert question["body"] == [
        {"kind": "text", "text": "질문 안의 둘째 줄"},
        {"kind": "text", "text": "① 첫째 선지"},
        {"kind": "text", "text": "선지 뒤 설명"},
    ]


@pytest.mark.parametrize(
    ("content_type", "suffix"),
    [
        ("image/png", ".png"),
        ("image/jpeg", ".jpg"),
        ("image/bmp", ".bmp"),
        ("image/tiff", ".tiff"),
        ("image/svg+xml", ".svg"),
    ],
)
def test_image_suffix_preserves_recognized_formats(content_type, suffix):
    """Known DOCX image content must retain a usable file extension."""
    assert yama_word_obsidian._image_suffix(content_type) == suffix


def test_image_suffix_rejects_unknown_content_instead_of_emitting_bin():
    """An unknown image type must stop parsing rather than produce an unusable .bin link."""
    with pytest.raises(yama_word_obsidian.SkillInputError, match="Unsupported image"):
        yama_word_obsidian._image_suffix("image/webp")


def test_parse_docx_rejects_invalid_extension(tmp_path):
    """Accepting a non-DOCX input is a bug."""
    with pytest.raises(yama_word_obsidian.SkillInputError):
        yama_word_obsidian.parse_docx(tmp_path / "questions.txt", tmp_path / "work")


def test_parse_docx_rejects_docx_without_questions(tmp_path):
    """Returning an empty question bank is a bug."""
    with pytest.raises(yama_word_obsidian.SkillInputError):
        parse_fixture(tmp_path, include_questions=False)


def test_parse_docx_rejects_question_with_empty_stem(tmp_path):
    """Silently accepting a question marker without a stem is a bug."""
    with pytest.raises(yama_word_obsidian.SkillInputError):
        parse_fixture(tmp_path, empty_stem=True)


def test_parse_cli_corrupt_docx_writes_compact_fatal_report_without_questions(tmp_path):
    """A corrupt DOCX must produce a machine-readable fatal gate and no partial IR."""
    corrupt = tmp_path / "corrupt.docx"
    corrupt.write_bytes(b"not a zip package")
    work_dir = tmp_path / "work"

    completed = subprocess.run(
        [
            sys.executable,
            str(SCRIPT_PATH),
            "parse",
            "--docx",
            str(corrupt),
            "--work-dir",
            str(work_dir),
        ],
        capture_output=True,
        encoding="utf-8",
        env={**os.environ, "PYTHONUTF8": "1"},
        check=False,
    )

    assert completed.returncode == 1
    assert "\n" not in completed.stdout.rstrip("\n")
    output = json.loads(completed.stdout)
    assert output["verdict"] == "CHECK"
    report = json.loads((work_dir / "parse_report.json").read_text(encoding="utf-8"))
    assert report["verdict"] == "CHECK"
    assert report["fatal_reasons"]
    assert not (work_dir / "questions.json").exists()


def test_parse_report_identifies_a_malformed_question_like_candidate(tmp_path):
    """A bold bracketed line with an invalid year prefix must not disappear from diagnostics."""
    path = tmp_path / "malformed.docx"
    document = Document()
    add_paragraph(document, "미생물학 1차 기출 야마", size=16, centered=True)
    add_paragraph(document, "멸균과 소독 (송창화 교수님)", size=12, centered=True)
    add_paragraph(document, "멸균과 소독 — 송창화", bold=True, size=13)
    add_paragraph(document, "[차수미상] 질문처럼 보이는 문장", bold=True, size=12)
    document.save(path)
    work_dir = tmp_path / "work"

    completed = run_cli(
        ["parse", "--docx", str(path), "--work-dir", str(work_dir)]
    )

    assert completed.returncode == 1
    report = json.loads((work_dir / "parse_report.json").read_text(encoding="utf-8"))
    assert report["verdict"] == "CHECK"
    assert report["malformed_candidates"] == [
        {
            "paragraph": 4,
            "text": "[차수미상] 질문처럼 보이는 문장",
            "reason": "invalid year prefix",
        }
    ]
    assert not (work_dir / "questions.json").exists()


def test_parse_accepts_editor_comment_block_and_captures_its_notes(tmp_path):
    """The standard '[정리자 comment]' block is metadata, not a malformed question."""
    path = tmp_path / "editorial.docx"
    document = Document()
    add_paragraph(document, "미생물학 1차 기출 야마", size=16, centered=True)
    add_paragraph(document, "멸균과 소독 (송창화 교수님)", size=12, centered=True)
    add_paragraph(document, "[정리자 comment]", bold=True)
    add_paragraph(document, "- 담당 교수 주의: 2026학년도부터 담당이 바뀝니다.", size=10, indent=True)
    add_paragraph(document, "- 표기 안내: [25,23]=복수 연도 출제(병합).", size=10, indent=True)
    add_paragraph(document, "[25, 23] 피부 소독에 적합한 것은?", bold=True)
    document.save(path)
    work_dir = tmp_path / "work"

    completed = run_cli(["parse", "--docx", str(path), "--work-dir", str(work_dir)])

    assert completed.returncode == 0
    report = json.loads((work_dir / "parse_report.json").read_text(encoding="utf-8"))
    assert report["verdict"] == "OK"
    assert report["malformed_candidates"] == []
    assert report["counts"]["questions"] == 1
    assert report["editor_notes"] == [
        "- 담당 교수 주의: 2026학년도부터 담당이 바뀝니다.",
        "- 표기 안내: [25,23]=복수 연도 출제(병합).",
    ]
    ir = json.loads((work_dir / "questions.json").read_text(encoding="utf-8"))
    assert ir["meta"]["editor_notes"] == report["editor_notes"]
    assert ir["sections"][0]["questions"][0]["body"] == []


def _merged_choice_docx(path):
    document = Document()
    add_paragraph(document, "미생물학 1차 기출 야마", size=16, centered=True)
    add_paragraph(document, "멸균과 소독 (송창화 교수님)", size=12, centered=True)
    add_paragraph(document, "멸균과 소독 — 송창화", bold=True, size=13)
    add_paragraph(document, "[25, 23] 피부 소독에 적합한 것은?", bold=True, size=12)
    add_paragraph(document, "1) Chlorhexidine", indent=True)
    add_paragraph(document, "2) Ethylene oxide", indent=True)
    add_paragraph(document, "※ 선지 통합 — 아래는 다른 연도 복기에서만 등장한 선지", indent=True)
    add_paragraph(document, "[25] ③ Alcohol", indent=True)
    add_paragraph(document, "▸ 교안 p.14 — 피부·점막 소독제.", indent=True)
    add_paragraph(document, "[24] 고압증기멸균의 조건은?", bold=True, size=12)
    add_paragraph(document, "[24] 1) 121℃", indent=True)
    add_paragraph(document, "[24] 2) 60℃", indent=True)
    document.save(path)


def test_parse_accepts_year_tagged_merged_choices(tmp_path):
    """Year-tagged choice lines are provenance metadata, not malformed questions."""
    path = tmp_path / "merged.docx"
    _merged_choice_docx(path)
    work_dir = tmp_path / "work"

    completed = run_cli(["parse", "--docx", str(path), "--work-dir", str(work_dir)])

    assert completed.returncode == 0
    report = json.loads((work_dir / "parse_report.json").read_text(encoding="utf-8"))
    assert report["verdict"] == "OK"
    assert report["malformed_candidates"] == []
    assert report["counts"]["questions"] == 2

    ir = json.loads((work_dir / "questions.json").read_text(encoding="utf-8"))
    qs = ir["sections"][0]["questions"]
    # Inside a '※ 선지 통합' block the tagged line is demoted to an annotation, so its
    # ③ cannot collide with a marker the question already owns.
    assert qs[0]["body"] == [
        {"kind": "text", "text": "1) Chlorhexidine"},
        {"kind": "text", "text": "2) Ethylene oxide"},
        {"kind": "text", "text": "※ 선지 통합 — 아래는 다른 연도 복기에서만 등장한 선지"},
        {"kind": "text", "text": "· 25년 복기: ③ Alcohol"},
    ]
    # Outside such a block the tagged lines are the question's only choices, so the
    # marker has to stay at the head or the question stops being 객관식.
    assert qs[1]["body"] == [
        {"kind": "text", "text": "1) 121℃ (24년 복기)"},
        {"kind": "text", "text": "2) 60℃ (24년 복기)"},
    ]
    assert qs[1]["type"] == "객관식"


def test_parse_moves_editor_tip_lines_out_of_the_question_body(tmp_path):
    """A '▸' tip carries the answer; leaving it in the body would spoil the question."""
    path = tmp_path / "tips.docx"
    _merged_choice_docx(path)
    work_dir = tmp_path / "work"

    completed = run_cli(["parse", "--docx", str(path), "--work-dir", str(work_dir)])

    assert completed.returncode == 0
    report = json.loads((work_dir / "parse_report.json").read_text(encoding="utf-8"))
    assert report["question_editor_notes"] == [
        {"qid": "q001", "text": "교안 p.14 — 피부·점막 소독제."}
    ]
    ir = json.loads((work_dir / "questions.json").read_text(encoding="utf-8"))
    body_text = [
        item.get("text", "")
        for question in ir["sections"][0]["questions"]
        for item in question["body"]
    ]
    assert not any("▸" in text for text in body_text)


def test_parse_still_rejects_an_unindented_year_line_that_is_not_bold(tmp_path):
    """Relaxing merged choices must not swallow a genuinely broken question line."""
    path = tmp_path / "broken.docx"
    document = Document()
    add_paragraph(document, "미생물학 1차 기출 야마", size=16, centered=True)
    add_paragraph(document, "멸균과 소독 (송창화 교수님)", size=12, centered=True)
    add_paragraph(document, "멸균과 소독 — 송창화", bold=True, size=13)
    add_paragraph(document, "[25, 23] 피부 소독에 적합한 것은?", bold=True, size=12)
    add_paragraph(document, "[24] 굵게 지정을 빠뜨린 문항")
    document.save(path)
    work_dir = tmp_path / "work"

    completed = run_cli(["parse", "--docx", str(path), "--work-dir", str(work_dir)])

    assert completed.returncode == 1
    report = json.loads((work_dir / "parse_report.json").read_text(encoding="utf-8"))
    assert report["malformed_candidates"] == [
        {
            "paragraph": 5,
            "text": "[24] 굵게 지정을 빠뜨린 문항",
            "reason": "question prefix lacks required bold/unindented formatting",
        }
    ]
    assert not (work_dir / "questions.json").exists()


def test_section_heading_keeps_a_descriptive_current_label_readable(tmp_path):
    """'출제: 홍장희 (현재 담당: 김인수)' must not be wrapped as '(… 교수님)'."""
    assert yama_word_obsidian._section_heading(
        {"kind": "main", "topic": "이뇨제 1·2", "current": "송창화"}
    ) == "## 이뇨제 1·2 (송창화 교수님)"
    assert yama_word_obsidian._section_heading(
        {"kind": "main", "topic": "이뇨제 1·2", "current": "출제: 홍장희 (현재 담당: 김인수)"}
    ) == "## 이뇨제 1·2 — 출제: 홍장희 (현재 담당: 김인수)"


def test_subtitle_entries_keep_a_topic_that_contains_a_separator(tmp_path):
    """'종양이해의 기초 (1)·(2)' must not be split at the '·' inside the topic."""
    assert yama_word_obsidian._split_subtitle_entries(
        "종양이해의 기초 (1)·(2) (강동욱 교수님)"
    ) == [["종양이해의 기초 (1)·(2)", "강동욱"]]
    assert yama_word_obsidian._split_subtitle_entries(
        "멸균과 소독 (송창화 교수님) · 종양 (김철수 교수님)"
    ) == [["멸균과 소독", "송창화"], ["종양", "김철수"]]
    assert yama_word_obsidian._split_subtitle_entries("제목만 있고 교수 없음") == []


def test_parse_report_warns_when_document_title_metadata_is_missing(tmp_path):
    """A parseable bank with missing title metadata must expose that limitation."""
    path = tmp_path / "missing-title.docx"
    document = Document()
    add_paragraph(document, "멸균과 소독 (송창화 교수님)", size=12, centered=True)
    add_paragraph(document, "멸균과 소독 — 송창화", bold=True, size=13)
    add_paragraph(document, "[25] 질문", bold=True, size=12)
    add_paragraph(document, "① 정답", indent=True)
    document.save(path)
    work_dir = tmp_path / "work"

    completed = run_cli(
        ["parse", "--docx", str(path), "--work-dir", str(work_dir)]
    )

    assert completed.returncode == 0
    report = json.loads((work_dir / "parse_report.json").read_text(encoding="utf-8"))
    assert report["verdict"] == "OK"
    assert report["warnings"] == ["document title metadata was not recognized"]


def valid_objective_ir():
    return {
        "meta": {"n_questions": 1},
        "sections": [
            {
                "kind": "main",
                "topic": "멸균과 소독",
                "current": "송창화",
                "questions": [
                    {
                        "qid": "q001",
                        "type": "객관식",
                        "body": [
                            {"kind": "text", "text": "① Chlorhexidine"},
                            {"kind": "text", "text": "② Ethylene oxide"},
                        ],
                    }
                ],
            }
        ],
    }


def valid_objective_answer():
    return {
        "qid": "q001",
        "type": "객관식",
        "correct": ["①"],
        "correct_text": "Chlorhexidine",
        "answer_overview": "피부와 점막에 적용할 수 있는 소독제임.",
        "lecture_evidence": [{"location": "교안 p.14", "text": "피부·점막 소독제"}],
        "transcript_evidence": [],
        "coverage": "complete",
        "standard_textbook_used": False,
        "warning": "",
        "limitation": "",
        "textbook_supplement": "",
        "textbook_source": "",
        "uncertain": False,
        "choices": [
            {
                "marker": "①",
                "verdict": "O",
                "label": "Chlorhexidine",
                "explanation": "세포막을 손상시키고 잔류 효과가 있음.",
            },
            {
                "marker": "②",
                "verdict": "X",
                "label": "Ethylene oxide",
                "explanation": "열에 약한 기구용 기체 멸균제임.",
            },
        ],
        "essay_lines": [],
    }


def answer_for_type(final_type):
    answer = valid_objective_answer()
    answer["type"] = final_type
    if final_type in yama_word_obsidian.SUBJECTIVE_TYPES:
        answer.update(
            {
                "correct": [],
                "correct_text": "",
                "answer_overview": "",
                "choices": [],
                "essay_lines": ["시험에 제출할 수 있는 서술형 답안."],
            }
        )
    return answer


def valid_answer_document():
    return {
        "comment_lines": [
            "**수업 주제** — 멸균과 소독의 원리",
            "**시험 포인트** — 피부 소독제 구분",
            "**시험 포인트** — 고압증기멸균 조건",
        ],
        "answers": [valid_objective_answer()],
    }


def issue_codes(issues, qid=None):
    return {
        issue["code"]
        for issue in issues
        if qid is None or issue["qid"] == qid
    }


def test_answer_validation_reports_missing_answers():
    """Removing an IR question's answer must be reported as missing_answer."""
    answers = valid_answer_document()
    answers["answers"] = []

    assert "missing_answer" in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001"
    )


def test_answer_validation_reports_missing_objective_choice():
    """Dropping a structured choice must be reported as choice_coverage."""
    answers = valid_answer_document()
    answers["answers"][0]["choices"].pop()

    assert "choice_coverage" in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001"
    )


def test_answer_validation_requires_textbook_warning_for_partial_coverage():
    """Allowing textbook use without its warning would hide a source limitation."""
    answers = valid_answer_document()
    answer = answers["answers"][0]
    answer["coverage"] = "partial"
    answer["standard_textbook_used"] = True

    assert "textbook_warning_required" in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001"
    )


def test_answer_validation_requires_textbook_details_after_warning():
    """Allowing an undocumented textbook supplement would obscure its basis."""
    answers = valid_answer_document()
    answer = answers["answers"][0]
    answer["coverage"] = "partial"
    answer["standard_textbook_used"] = True
    answer["warning"] = "표준교과서 보충 내용이 포함됨."

    assert "textbook_details_required" in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001"
    )


def test_answer_validation_rejects_textbook_use_with_complete_coverage():
    """Permitting textbook use for complete coverage misstates the source basis."""
    answers = valid_answer_document()
    answers["answers"][0]["standard_textbook_used"] = True

    assert "complete_cannot_use_textbook" in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001"
    )


def test_answer_validation_requires_both_evidence_sources_for_conflict():
    """Treating a one-sided account as a conflict would misrepresent the evidence."""
    answers = valid_answer_document()
    answer = answers["answers"][0]
    answer["coverage"] = "conflict"
    answer["warning"] = "강의와 녹음 내용이 서로 다름."

    assert "conflict_evidence_required" in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001"
    )


def test_answer_validation_reports_unknown_and_duplicate_ids():
    """Accepting unknown or repeated records breaks one-answer-per-question coverage."""
    answers = valid_answer_document()
    duplicate = copy.deepcopy(answers["answers"][0])
    unknown = copy.deepcopy(answers["answers"][0])
    unknown["qid"] = "q999"
    answers["answers"].extend([duplicate, unknown])

    issues = yama_word_obsidian.validate_answers(valid_objective_ir(), answers)
    assert "duplicate_qid" in issue_codes(issues, "q001")
    assert "unknown_qid" in issue_codes(issues, "q999")


def test_answer_validation_reports_bad_type_coverage_and_verdict():
    """Accepting unsupported type, coverage, or verdict values breaks the contract."""
    answers = valid_answer_document()
    answer = answers["answers"][0]
    answer["type"] = "잘못된 유형"
    answer["coverage"] = "unknown"
    answer["choices"][0]["verdict"] = "?"

    codes = issue_codes(yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001")
    assert {"invalid_type", "invalid_coverage", "choice_verdict"} <= codes


def test_answer_validation_rejects_supported_type_that_mismatches_certain_parser_type():
    """A certain parsed question type must not be relabeled by the answer record."""
    answers = valid_answer_document()
    answers["answers"][0]["type"] = "서술형"

    assert "type_mismatch" in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001"
    )


def test_answer_validation_allows_supported_type_when_parser_type_is_uncertain():
    """An uncertain parser inference permits a semantic reviewer to choose a valid type."""
    ir = valid_objective_ir()
    ir["sections"][0]["questions"][0]["type_uncertain"] = True
    answers = valid_answer_document()
    answers["answers"][0]["type"] = "서술형"

    codes = issue_codes(yama_word_obsidian.validate_answers(ir, answers), "q001")

    assert "type_mismatch" not in codes
    assert "invalid_type" not in codes


@pytest.mark.parametrize(
    ("parsed_type", "final_type"),
    [
        ("서술형", "객관식"),
        ("객관식", "단답형"),
        ("객관식", "보기형"),
        ("객관식", "서술형"),
        ("서술형", "매칭형"),
    ],
)
def test_uncertain_final_type_drives_validation_rendering_and_qc(parsed_type, final_type):
    """Using the parser type in any later phase makes a valid semantic resolution inconsistent."""
    ir = render_ir()
    question = ir["sections"][0]["questions"][0]
    question["type"] = parsed_type
    question["type_uncertain"] = True
    answers = valid_answer_document()
    answers["answers"] = [answer_for_type(final_type)]

    assert yama_word_obsidian.validate_answers(ir, answers) == []
    markdown = yama_word_obsidian.render_markdown(ir, answers)
    assert f"> [!question] [{final_type}]" in markdown
    if final_type in yama_word_obsidian.OBJECTIVE_TYPES:
        assert "① (O)" in markdown
    else:
        assert "시험에 제출할 수 있는 서술형 답안." in markdown
        assert "① (O)" not in markdown
    assert yama_word_obsidian.run_qc(ir, answers, markdown, "word")["verdict"] == "OK"


def test_final_question_type_rejects_an_invalid_semantic_resolution():
    """An uncertain parser flag must not permit a nonstandard final type."""
    question = render_ir()["sections"][0]["questions"][0]
    question["type_uncertain"] = True

    with pytest.raises(yama_word_obsidian.SkillInputError, match="final type"):
        yama_word_obsidian.final_question_type(question, {"type": "논술형"})


@pytest.mark.parametrize("field", ["standard_textbook_used", "uncertain"])
def test_answer_validation_rejects_string_boolean_fields(field):
    """Truthy strings must not select textbook or uncertainty rendering branches."""
    answers = valid_answer_document()
    answers["answers"][0][field] = "false"

    assert "invalid_boolean" in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001"
    )


@pytest.mark.parametrize(
    "evidence",
    [
        {},
        {"location": "교안 p.14"},
        {"location": "", "text": ""},
    ],
    ids=["empty_object", "missing_text", "empty_strings"],
)
def test_answer_validation_rejects_malformed_evidence_and_does_not_count_it_as_coverage(evidence):
    """Malformed evidence must be reported and cannot satisfy the source-coverage gate."""
    answers = valid_answer_document()
    answers["answers"][0]["lecture_evidence"] = [evidence]

    issues = yama_word_obsidian.validate_answers(valid_objective_ir(), answers)

    assert "invalid_evidence" in issue_codes(issues, "q001")
    assert "evidence_required" in issue_codes(issues, "q001")
    with pytest.raises(yama_word_obsidian.SkillInputError):
        yama_word_obsidian.render_markdown(valid_objective_ir(), answers)


def test_answer_validation_requires_subjective_essay_lines():
    """Accepting an empty subjective answer produces an unusable solution."""
    ir = valid_objective_ir()
    ir["sections"][0]["questions"][0]["type"] = "서술형"
    answers = valid_answer_document()
    answers["answers"][0]["type"] = "서술형"

    assert "subjective_answer_required" in issue_codes(
        yama_word_obsidian.validate_answers(ir, answers), "q001"
    )


def test_answer_validation_rejects_dense_unstructured_subjective_prose():
    """A multi-line wall of prose is valid JSON but not a readable exam answer."""
    ir = valid_objective_ir()
    ir["sections"][0]["questions"][0]["type"] = "서술형"
    answers = valid_answer_document()
    answers["answers"] = [answer_for_type("서술형")]
    answers["answers"][0]["essay_lines"] = [
        "첫 번째 설명 문장이다.",
        "두 번째 설명 문장이다.",
        "세 번째 설명 문장이다.",
    ]

    assert "answer_readability" in issue_codes(
        yama_word_obsidian.validate_answers(ir, answers), "q001"
    )


def test_answer_validation_rejects_an_overlong_subjective_line():
    """One very long quote line renders as an unreadable wall inside the tip."""
    ir = valid_objective_ir()
    ir["sections"][0]["questions"][0]["type"] = "서술형"
    answers = valid_answer_document()
    answers["answers"] = [answer_for_type("서술형")]
    answers["answers"][0]["essay_lines"] = ["**정의** — " + ("가" * 141)]

    assert "answer_line_length" in issue_codes(
        yama_word_obsidian.validate_answers(ir, answers), "q001"
    )


def test_answer_validation_rejects_a_malformed_subjective_table():
    """A table separator with the wrong column count must not pass into Obsidian."""
    ir = valid_objective_ir()
    ir["sections"][0]["questions"][0]["type"] = "서술형"
    answers = valid_answer_document()
    answers["answers"] = [answer_for_type("서술형")]
    answers["answers"][0]["essay_lines"] = [
        "두 조건의 비교는 다음과 같다.",
        "| 조건 | 값 |",
        "|---|",
        "| 온도 | 121℃ |",
    ]

    assert "answer_table" in issue_codes(
        yama_word_obsidian.validate_answers(ir, answers), "q001"
    )


@pytest.mark.parametrize(
    "callout, expected_code",
    [
        ({"type": "abstract", "title": "암기", "lines": ["내용"]}, "explanation_callout_type"),
        ({"type": "info", "title": "", "lines": ["내용"]}, "explanation_callout_structure"),
        ({"type": "info", "title": "기전", "lines": []}, "explanation_callout_structure"),
        ({"type": "info", "title": "기전", "lines": ["두 줄\n주입"]}, "multiline_field"),
    ],
)
def test_answer_validation_rejects_malformed_explanation_callouts(callout, expected_code):
    """Optional explanation boxes must not reintroduce memory boxes or callout injection."""
    answers = valid_answer_document()
    answers["answers"][0]["explanation_callouts"] = [callout]

    assert expected_code in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001"
    )


@pytest.mark.parametrize(
    ("invalid_line", "expected_code"),
    [
        ({}, "invalid_structure"),
        ([], "invalid_structure"),
        (7, "invalid_structure"),
        ("", "invalid_structure"),
        ("첫 줄\n둘째 줄", "multiline_field"),
    ],
    ids=["dict", "list", "number", "empty", "multiline"],
)
def test_subjective_essay_lines_validate_every_entry_and_block_render_qc_crashes(
    invalid_line, expected_code
):
    """A valid first essay line must not hide a malformed later entry."""
    ir = render_ir()
    ir["sections"][0]["questions"][0]["type"] = "서술형"
    answers = valid_answer_document()
    answer = answer_for_type("서술형")
    answer["essay_lines"] = ["valid line", invalid_line]
    answers["answers"] = [answer]

    issues = yama_word_obsidian.validate_answers(ir, answers)

    assert expected_code in issue_codes(issues, "q001")
    with pytest.raises(yama_word_obsidian.SkillInputError):
        yama_word_obsidian.render_markdown(ir, answers)
    report = yama_word_obsidian.run_qc(ir, answers, "", "word")
    assert report["verdict"] == "CHECK"
    assert expected_code in issue_codes(report["issues"], "q001")


@pytest.mark.parametrize(
    "comment_lines",
    [
        ["**수업 주제** — 하나", "**시험 포인트** — 둘"],
        ["수업 주제 — 멸균", "**시험 포인트** — 피부", "**시험 포인트** — 증기"],
    ],
    ids=["count", "prefix"],
)
def test_answer_validation_reports_invalid_comment_lines(comment_lines):
    """Invalid comment metadata must be reported as comment_lines."""
    answers = valid_answer_document()
    answers["comment_lines"] = comment_lines

    assert "comment_lines" in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "document"
    )


def test_answer_validation_accepts_pristine_document_without_mutating_inputs():
    """A valid document must remain valid and validation must not alter either input."""
    ir = valid_objective_ir()
    answers = valid_answer_document()
    ir_before = copy.deepcopy(ir)
    answers_before = copy.deepcopy(answers)

    assert yama_word_obsidian.validate_answers(ir, answers) == []
    assert ir == ir_before
    assert answers == answers_before


def test_validate_answers_cli_reports_check_and_nonzero_for_issues(tmp_path, capsys):
    """Returning success for validation issues would let invalid answers pass onward."""
    questions_path = tmp_path / "questions.json"
    answers_path = tmp_path / "answers.json"
    write_bound_questions(
        questions_path,
        valid_objective_ir(),
        tmp_path / "source.docx",
        tmp_path,
    )
    answers = valid_answer_document()
    answers["answers"][0]["choices"].pop()
    answers_path.write_text(json.dumps(answers), encoding="utf-8")

    result = yama_word_obsidian.main(
        ["validate-answers", "--questions", str(questions_path), "--answers", str(answers_path)]
    )

    assert result == 1
    assert json.loads(capsys.readouterr().out)["verdict"] == "CHECK"


@pytest.mark.parametrize(
    ("path", "value"),
    [
        (("sections",), None),
        (("sections", 0, "questions"), None),
        (("sections",), [None]),
        (("sections", 0, "questions"), [None]),
    ],
    ids=["sections_null", "questions_null", "section_record", "question_record"],
)
def test_answer_validation_reports_invalid_nested_ir_structure(path, value):
    """Malformed IR containers or records must report invalid_structure without crashing."""
    ir = valid_objective_ir()
    target = ir
    for part in path[:-1]:
        target = target[part]
    target[path[-1]] = value

    assert "invalid_structure" in issue_codes(
        yama_word_obsidian.validate_answers(ir, valid_answer_document()), "document"
    )


def test_answer_validation_reports_non_dict_answer_record_as_invalid_structure():
    """A non-object answer record must be reported rather than silently accepted."""
    answers = valid_answer_document()
    answers["answers"].append(None)

    assert "invalid_structure" in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "document"
    )


def test_answer_validation_reports_non_dict_choice_as_structure_and_coverage_error():
    """A non-object choice cannot satisfy exact immutable-marker coverage."""
    answers = valid_answer_document()
    answers["answers"][0]["choices"].append(None)

    codes = issue_codes(yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001")
    assert {"invalid_structure", "choice_coverage"} <= codes


def test_answer_validation_reports_list_marker_as_structure_and_coverage_error():
    """A list marker must not crash or count as a valid immutable marker."""
    answers = valid_answer_document()
    answers["answers"][0]["choices"][0]["marker"] = ["①"]

    codes = issue_codes(yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001")
    assert {"invalid_structure", "choice_coverage"} <= codes


def test_answer_validation_reports_null_marker_and_extra_choice_as_coverage_errors():
    """Null and extra markers must not be accepted as exact choice coverage."""
    answers = valid_answer_document()
    answers["answers"][0]["choices"][1]["marker"] = None
    extra = copy.deepcopy(answers["answers"][0]["choices"][0])
    extra["marker"] = "③"
    answers["answers"][0]["choices"].append(extra)

    assert "choice_coverage" in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001"
    )


def test_answer_validation_reports_duplicate_choice_marker_as_coverage_error():
    """Two records for one marker must not count as exact choice coverage."""
    answers = valid_answer_document()
    answers["answers"][0]["choices"][1]["marker"] = "①"

    assert "choice_coverage" in issue_codes(
        yama_word_obsidian.validate_answers(valid_objective_ir(), answers), "q001"
    )


@pytest.mark.parametrize(
    ("mutation", "expected"),
    [
        ("correct_object", "invalid_structure"),
        ("correct_unknown", "correct_coverage"),
        ("correct_duplicate", "correct_coverage"),
        ("verdict_contradiction", "correct_verdict_mismatch"),
    ],
)
def test_answer_validation_rejects_malformed_or_contradictory_correct_markers(
    mutation, expected
):
    """Malformed or contradictory correct markers must stop before renderer string joins."""
    answers = valid_answer_document()
    answer = answers["answers"][0]
    if mutation == "correct_object":
        answer["correct"] = [{}]
    elif mutation == "correct_unknown":
        answer["correct"] = ["③"]
    elif mutation == "correct_duplicate":
        answer["correct"] = ["①", "①"]
    else:
        answer["choices"][0]["verdict"] = "X"

    issues = yama_word_obsidian.validate_answers(valid_objective_ir(), answers)

    assert expected in issue_codes(issues, "q001")
    with pytest.raises(yama_word_obsidian.SkillInputError):
        yama_word_obsidian.render_markdown(valid_objective_ir(), answers)


def test_answer_validation_reports_unknown_body_kind_without_render_crash():
    """An unknown body record must be a compact validation error, not a renderer KeyError."""
    ir = valid_objective_ir()
    ir["sections"][0]["questions"][0]["body"].append(
        {"kind": "audio", "path": "clip.mp3"}
    )

    issues = yama_word_obsidian.validate_answers(ir, valid_answer_document())

    assert "invalid_structure" in issue_codes(issues, "q001")
    with pytest.raises(yama_word_obsidian.SkillInputError):
        yama_word_obsidian.render_markdown(ir, valid_answer_document())


def test_answer_validation_reports_duplicate_ir_qid():
    """Two immutable records with one qid cannot be safely joined to one answer."""
    ir = valid_objective_ir()
    duplicate = copy.deepcopy(ir["sections"][0]["questions"][0])
    ir["sections"][0]["questions"].append(duplicate)

    assert "duplicate_ir_qid" in issue_codes(
        yama_word_obsidian.validate_answers(ir, valid_answer_document()), "q001"
    )


@pytest.mark.parametrize(
    "path",
    [
        "../outside.png",
        "동봉 이미지/../outside.png",
        "다른 폴더/base.png",
    ],
)
def test_answer_validation_rejects_unsafe_image_body_paths(path):
    """An unsafe image path must fail validation before any filesystem operation."""
    ir = valid_objective_ir()
    ir["sections"][0]["questions"][0]["body"].append(
        {"kind": "image", "path": path}
    )

    assert "image_path" in issue_codes(
        yama_word_obsidian.validate_answers(ir, valid_answer_document()), "q001"
    )


def test_validate_answers_cli_prints_compact_json_for_valid_document(tmp_path, capsys):
    """Whitespace in CLI JSON would break the compact machine-readable contract."""
    questions_path = tmp_path / "questions.json"
    answers_path = tmp_path / "answers.json"
    write_bound_questions(
        questions_path,
        valid_objective_ir(),
        tmp_path / "source.docx",
        tmp_path,
    )
    answers_path.write_text(json.dumps(valid_answer_document()), encoding="utf-8")

    result = yama_word_obsidian.main(
        ["validate-answers", "--questions", str(questions_path), "--answers", str(answers_path)]
    )

    assert result == 0
    assert capsys.readouterr().out == '{"verdict":"OK","issues":[]}\n'


def render_ir():
    return {
        "meta": {"n_questions": 1, "work_root": ""},
        "sections": [
            {
                "kind": "main",
                "topic": "멸균과 소독",
                "current": "송창화",
                "questions": [
                    {
                        "qid": "q001",
                        "type": "객관식",
                        "years": [25, 23],
                        "word_order": 0,
                        "stem": "피부 소독에 적합한 것은?",
                        "body": [
                            {"kind": "text", "text": "① Chlorhexidine"},
                            {"kind": "text", "text": "② Ethylene oxide"},
                        ],
                    }
                ],
            }
        ],
    }


def test_sort_orders_by_word_order_without_mutating_section():
    """Sorting by any field other than word_order in word mode is a bug."""
    section = {
        "questions": [
            {"qid": "q003", "word_order": 2, "years": [21]},
            {"qid": "q001", "word_order": 0, "years": [23]},
            {"qid": "q002", "word_order": 1, "years": [25]},
        ]
    }
    before = copy.deepcopy(section)

    assert [q["qid"] for q in yama_word_obsidian.ordered_questions(section, "word")] == [
        "q001",
        "q002",
        "q003",
    ]
    assert section == before


def test_sort_orders_by_latest_year_with_stable_ties():
    """Reversing word order among same-year questions is a year-desc ordering bug."""
    section = {
        "questions": [
            {"qid": "q003", "word_order": 2, "years": [25, 21]},
            {"qid": "q001", "word_order": 0, "years": [23]},
            {"qid": "q002", "word_order": 1, "years": [25]},
        ]
    }

    assert [q["qid"] for q in yama_word_obsidian.ordered_questions(section, "year-desc")] == [
        "q002",
        "q003",
        "q001",
    ]


def test_sort_rejects_unknown_sort_mode():
    """Accepting an unspecified order would make output ordering ambiguous."""
    with pytest.raises(yama_word_obsidian.SkillInputError):
        yama_word_obsidian.ordered_questions({"questions": []}, "recent")


def test_render_markdown_has_exact_opening_without_legacy_lines():
    """Changing the required ownership notice or restoring legacy prose is a bug."""
    markdown = yama_word_obsidian.render_markdown(render_ir(), valid_answer_document())

    assert markdown.startswith(
        "> [!quote] 공지\n"
        "> 본 자료의 저작권은 **KAISTUDY**에 있습니다.\n"
        ">\n"
        "> > [!abstract] 정리 Comment\n"
        "> > **수업 주제** — 멸균과 소독의 원리\n"
        "> > **시험 포인트** — 피부 소독제 구분\n"
        "> > **시험 포인트** — 고압증기멸균 조건\n"
    )
    assert "AI로 초안을 짜고, 사람이 검수한 자료집입니다." not in markdown
    assert "참조 파일" not in markdown


def test_render_markdown_separates_question_and_answer_as_sibling_callouts():
    """A quoted blank keeps the answer inside the question instead of making a sibling box."""
    markdown = yama_word_obsidian.render_markdown(render_ir(), valid_answer_document())
    lines = markdown.splitlines()
    answer_index = lines.index("> [!answer]- 해설")

    assert lines[answer_index - 1] == ""
    assert lines[answer_index - 2].startswith("> ")


def test_lint_and_qc_reject_a_quoted_blank_before_an_answer_callout():
    """The canonical QC must independently catch the historical merged-callout defect."""
    ir = render_ir()
    answers = valid_answer_document()
    markdown = yama_word_obsidian.render_markdown(ir, answers)
    broken = markdown.replace("\n\n> [!answer]- 해설", "\n>\n> [!answer]- 해설", 1)

    assert "callout_boundary" in issue_codes(yama_word_obsidian.lint_markdown(broken))
    assert "callout_boundary" in issue_codes(
        yama_word_obsidian.run_qc(ir, answers, broken, "word")["issues"]
    )


def test_lint_and_qc_accept_supported_answer_child_callouts():
    """Readable explanation and evidence boxes are canonical answer children, not lint noise."""
    ir = render_ir()
    answers = valid_answer_document()
    answers["answers"][0]["explanation_callouts"] = [
        {"type": "info", "title": "기전 해설", "lines": ["세포막 손상 → 살균"]}
    ]
    markdown = yama_word_obsidian.render_markdown(ir, answers)

    assert yama_word_obsidian.lint_markdown(markdown) == []
    assert yama_word_obsidian.run_qc(ir, answers, markdown, "word")["verdict"] == "OK"


def test_lint_rejects_a_child_callout_without_a_parent_depth_separator():
    """Sibling child boxes merge when their separator stays at child depth."""
    ir = render_ir()
    answers = valid_answer_document()
    answers["answers"][0]["explanation_callouts"] = [
        {"type": "info", "title": "기전 해설", "lines": ["세포막 손상 → 살균"]}
    ]
    markdown = yama_word_obsidian.render_markdown(ir, answers)
    broken = markdown.replace("\n>\n> > [!info] 기전 해설", "\n> >\n> > [!info] 기전 해설", 1)

    assert "child_callout_separator" in issue_codes(
        yama_word_obsidian.lint_markdown(broken)
    )


def _subjective_table_markdown():
    ir = render_ir()
    ir["sections"][0]["questions"][0]["type"] = "서술형"
    answers = valid_answer_document()
    answers["answers"] = [answer_for_type("서술형")]
    answers["answers"][0]["essay_lines"] = [
        "두 방법의 비교는 다음과 같다.",
        "| 항목 | A | B |",
        "|---|---|---|",
        "| **온도** | 121℃ | 60℃ |",
    ]
    return yama_word_obsidian.render_markdown(ir, answers)


def test_lint_rejects_a_table_attached_to_preceding_prose():
    """A table without its nested blank separator renders as raw pipe text in Obsidian."""
    markdown = _subjective_table_markdown()
    broken = markdown.replace("\n> >\n> > | 항목 |", "\n> > | 항목 |", 1)

    assert "table_separation" in issue_codes(yama_word_obsidian.lint_markdown(broken))


def test_lint_rejects_mismatched_rendered_table_columns():
    """QC must inspect rendered table columns instead of trusting canonical generation alone."""
    markdown = _subjective_table_markdown()
    broken = markdown.replace("| **온도** | 121℃ | 60℃ |", "| **온도** | 121℃ |", 1)

    assert "table_columns" in issue_codes(yama_word_obsidian.lint_markdown(broken))


def test_render_question_uses_year_only_header_and_preserves_body_items():
    """Adding question numbers or altering IR body text/images is a rendering bug."""
    question = render_ir()["sections"][0]["questions"][0]
    question["body"].insert(1, {"kind": "image", "path": "동봉 이미지/base_001.png"})
    body_before = copy.deepcopy(question["body"])

    assert yama_word_obsidian.render_question_header(question, "객관식") == "> [!question] [객관식] 25년 · 23년\n> 피부 소독에 적합한 것은?"
    assert yama_word_obsidian.render_question_body(question) == [
        "> ① Chlorhexidine",
        "> ![[동봉 이미지/base_001.png]]",
        "> ② Ethylene oxide",
    ]
    assert question["body"] == body_before


def test_render_answer_renders_complete_objective_without_warning():
    """Emitting a warning for complete evidence would misstate source coverage."""
    lines = yama_word_obsidian.render_answer(
        render_ir()["sections"][0]["questions"][0], valid_objective_answer()
    )

    assert lines[:4] == [
        "> [!answer]- 해설",
        ">",
        "> > [!tip] 답안",
        "> > **정답 ① Chlorhexidine**",
    ]
    assert "> > - ① (O) **Chlorhexidine** — 세포막을 손상시키고 잔류 효과가 있음." in lines
    assert "> > [!cite]- 근거" in lines
    assert "> > **강의록 근거** — 교안 p.14 「피부·점막 소독제」" in lines
    assert all("[!warning]" not in line for line in lines)


def test_render_answer_uses_bullets_and_moves_full_evidence_to_a_collapsed_callout():
    """The primary tip should scan quickly while full provenance remains available on demand."""
    answer = valid_objective_answer()
    answer["lecture_evidence"].append(
        {"location": "교안 p.15", "text": "잔류 효과가 오래 지속됨"}
    )

    lines = yama_word_obsidian.render_answer(
        render_ir()["sections"][0]["questions"][0], answer
    )

    assert "> > - ① (O) **Chlorhexidine** — 세포막을 손상시키고 잔류 효과가 있음." in lines
    assert "> > [!cite]- 근거" in lines
    cite_index = lines.index("> > [!cite]- 근거")
    assert lines[cite_index - 1] == ">"
    assert "> > **강의록 근거** — 교안 p.14 「피부·점막 소독제」" in lines
    assert "> > **강의록 근거** — 교안 p.15 「잔류 효과가 오래 지속됨」" in lines
    assert lines.count("> > **정답 ① Chlorhexidine**") == 1


def test_render_answer_groups_subjective_markdown_and_optional_explanation_callouts():
    """A readable essay uses semantic whitespace and may add focused explanation boxes."""
    question = render_ir()["sections"][0]["questions"][0]
    question["type"] = "서술형"
    answer = answer_for_type("서술형")
    answer["essay_lines"] = [
        "**고압증기멸균**은 포화 수증기로 미생물을 제거하는 방법이다.",
        "① **온도** — 121℃",
        "② **시간** — 15분",
        "가열 → 단백질 변성 → 사멸",
    ]
    answer["explanation_callouts"] = [
        {
            "type": "info",
            "title": "기전 해설",
            "lines": ["포화 수증기 → 잠열 전달 → 단백질 변성"],
        },
        {
            "type": "important",
            "title": "시험 포인트",
            "lines": ["**121℃·15분**을 함께 암기한다."],
        },
    ]

    lines = yama_word_obsidian.render_answer(question, answer)

    definition = lines.index("> > **고압증기멸균**은 포화 수증기로 미생물을 제거하는 방법이다.")
    first_item = lines.index("> > ① **온도** — 121℃")
    assert lines[definition + 1] == "> >"
    assert first_item == definition + 2
    assert "> > [!info] 기전 해설" in lines
    assert "> > [!important] 시험 포인트" in lines
    assert lines[lines.index("> > [!info] 기전 해설") - 1] == ">"


def test_render_answer_keeps_textbook_warning_short_and_details_inside_tip():
    """Moving limitation details into the warning hides the structured answer context."""
    answer = valid_objective_answer()
    answer.update(
        {
            "coverage": "partial",
            "standard_textbook_used": True,
            "warning": "제공된 강의록·전사본만으로 ② 선지를 판정할 수 없어 표준교과서 지식을 보충함.",
            "limitation": "Ethylene oxide의 적용 대상이 내부 자료에 없음.",
            "textbook_supplement": "Ethylene oxide는 열에 약한 기구를 위한 기체 멸균제임.",
            "textbook_source": "표준 미생물학 교과서 「멸균과 소독」 단원",
        }
    )

    lines = yama_word_obsidian.render_answer(render_ir()["sections"][0]["questions"][0], answer)

    assert lines[1:5] == [
        ">",
        "> > [!warning] 주의",
        "> > 제공된 강의록·전사본만으로 ② 선지를 판정할 수 없어 표준교과서 지식을 보충함.",
        ">",
    ]
    assert "> > **제공 자료의 한계** — Ethylene oxide의 적용 대상이 내부 자료에 없음." in lines
    assert "> > **표준교과서 보충** — Ethylene oxide는 열에 약한 기구를 위한 기체 멸균제임." in lines
    assert "> > 출처: 표준 미생물학 교과서 「멸균과 소독」 단원" in lines


def test_render_answer_keeps_textbook_details_and_complete_objective_analysis():
    """Textbook supplementation must not discard the validated overview or choice analysis."""
    answer = valid_objective_answer()
    answer.update(
        {
            "coverage": "partial",
            "standard_textbook_used": True,
            "warning": "제공 자료만으로는 ② 선지를 확정할 수 없음.",
            "limitation": "Ethylene oxide의 적용 대상이 내부 자료에 없음.",
            "textbook_supplement": "Ethylene oxide는 열에 약한 기구용 기체 멸균제임.",
            "textbook_source": "표준 미생물학 교과서 「멸균과 소독」 단원",
        }
    )

    lines = yama_word_obsidian.render_answer(
        render_ir()["sections"][0]["questions"][0], answer
    )

    assert lines[1:6] == [
        ">",
        "> > [!warning] 주의",
        "> > 제공 자료만으로는 ② 선지를 확정할 수 없음.",
        ">",
        "> > [!tip] 답안",
    ]
    assert "> > **제공 자료의 한계** — Ethylene oxide의 적용 대상이 내부 자료에 없음." in lines
    assert "> > **표준교과서 보충** — Ethylene oxide는 열에 약한 기구용 기체 멸균제임." in lines
    assert "> > - ① (O) **Chlorhexidine** — 세포막을 손상시키고 잔류 효과가 있음." in lines
    assert "> > [!cite]- 근거" in lines


def test_render_answer_shows_both_sources_once_when_evidence_conflicts():
    """Collapsing conflicting sources into one position conceals the conflict."""
    answer = valid_objective_answer()
    answer.update(
        {
            "coverage": "conflict",
            "warning": "강의와 녹음 내용이 서로 다름.",
            "transcript_evidence": [{"location": "전사 p.3", "text": "Ethylene oxide도 피부에 사용"}],
        }
    )

    lines = yama_word_obsidian.render_answer(render_ir()["sections"][0]["questions"][0], answer)

    assert "> > **전사본 근거** — 전사 p.3 「Ethylene oxide도 피부에 사용」" in lines
    rendered = "\n".join(lines)
    assert rendered.count("교안 p.14") == 1
    assert rendered.count("피부·점막 소독제") == 1
    assert rendered.count("전사 p.3") == 1
    assert rendered.count("Ethylene oxide도 피부에 사용") == 1


def test_render_answer_transcript_only_objective_consumes_primary_evidence_once():
    """The transcript evidence used by the headline must not be repeated below it."""
    answer = valid_objective_answer()
    answer.update(
        {
            "lecture_evidence": [],
            "transcript_evidence": [
                {"location": "전사 00:10", "text": "Chlorhexidine이 정답입니다"},
                {"location": "전사 00:12", "text": "잔류 효과를 기억하세요"},
            ],
        }
    )

    lines = yama_word_obsidian.render_answer(
        render_ir()["sections"][0]["questions"][0], answer
    )

    assert "> > **정답 ① Chlorhexidine**" in lines
    assert "> > - ① (O) **Chlorhexidine** — 세포막을 손상시키고 잔류 효과가 있음." in lines
    assert "> > [!cite]- 근거" in lines
    assert "> > 🎙️ 교수님: “Chlorhexidine이 정답입니다” — 전사 00:10" in lines
    assert "> > 🎙️ 교수님: “잔류 효과를 기억하세요” — 전사 00:12" in lines
    rendered = "\n".join(lines)
    assert rendered.count("전사 00:10") == 1
    assert rendered.count("Chlorhexidine이 정답입니다") == 1
    assert rendered.count("전사 00:12") == 1
    assert rendered.count("잔류 효과를 기억하세요") == 1


def test_render_answer_resolved_conflict_emits_each_source_position_once():
    """A resolved objective conflict must show both sources without repeating the headline source."""
    answer = valid_objective_answer()
    answer.update(
        {
            "coverage": "conflict",
            "warning": "강의록과 전사본의 진술이 충돌함.",
            "transcript_evidence": [
                {"location": "전사 00:42", "text": "최종적으로는 다른 맥락입니다"}
            ],
            "uncertain": False,
        }
    )

    lines = yama_word_obsidian.render_answer(
        render_ir()["sections"][0]["questions"][0], answer
    )

    assert "> > **정답 ① Chlorhexidine**" in lines
    assert "> > - ① (O) **Chlorhexidine** — 세포막을 손상시키고 잔류 효과가 있음." in lines
    assert "> > [!cite]- 근거" in lines
    assert "> > **강의록 근거** — 교안 p.14 「피부·점막 소독제」" in lines
    assert "> > **전사본 근거** — 전사 00:42 「최종적으로는 다른 맥락입니다」" in lines
    rendered = "\n".join(lines)
    assert rendered.count("교안 p.14") == 1
    assert rendered.count("피부·점막 소독제") == 1
    assert rendered.count("전사 00:42") == 1
    assert rendered.count("최종적으로는 다른 맥락입니다") == 1


def test_render_answer_renders_subjective_essay_without_choice_analysis():
    """Converting supplied essay Markdown into objective analysis loses answer structure."""
    question = render_ir()["sections"][0]["questions"][0]
    question["type"] = "서술형"
    answer = valid_objective_answer()
    answer.update(
        {
            "type": "서술형",
            "essay_lines": ["| 조건 | 값 |", "| --- | --- |", "121℃ → 15분"],
        }
    )

    lines = yama_word_obsidian.render_answer(question, answer)

    assert "> > | 조건 | 값 |" in lines
    assert "> > 121℃ → 15분" in lines
    assert not any("(O)" in line or "(X)" in line for line in lines)


def test_render_answer_keeps_subjective_textbook_provenance_inside_tip():
    """Subjective rendering must not discard a validated source gap or textbook provenance."""
    question = render_ir()["sections"][0]["questions"][0]
    question["type"] = "서술형"
    answer = answer_for_type("서술형")
    answer.update(
        {
            "coverage": "partial",
            "lecture_evidence": [],
            "standard_textbook_used": True,
            "warning": "제공 자료만으로는 결론을 확정할 수 없음.",
            "limitation": "강의록과 전사본에 판별 기준이 없음.",
            "textbook_supplement": "표준 분류 기준을 적용함.",
            "textbook_source": "표준 미생물학 교과서 — 멸균 원리 단원",
        }
    )

    assert yama_word_obsidian.render_answer(question, answer) == [
        "> [!answer]- 해설",
        ">",
        "> > [!warning] 주의",
        "> > 제공 자료만으로는 결론을 확정할 수 없음.",
        ">",
        "> > [!tip] 답안",
        "> > 시험에 제출할 수 있는 서술형 답안.",
        "> >",
        "> > **제공 자료의 한계** — 강의록과 전사본에 판별 기준이 없음.",
        "> >",
        "> > **표준교과서 보충** — 표준 분류 기준을 적용함.",
        "> > 출처: 표준 미생물학 교과서 — 멸균 원리 단원",
    ]


def test_render_answer_keeps_partial_limitation_without_internal_evidence():
    """A valid no-evidence partial record must not silently lose its disclosed limitation."""
    question = render_ir()["sections"][0]["questions"][0]
    question["type"] = "서술형"
    answer = answer_for_type("서술형")
    answer.update(
        {
            "coverage": "partial",
            "lecture_evidence": [],
            "transcript_evidence": [],
            "warning": "제공 자료에 직접 근거가 없음.",
            "limitation": "강의록과 전사본 모두 이 정의를 다루지 않음.",
        }
    )

    lines = yama_word_obsidian.render_answer(question, answer)

    assert lines.count(
        "> > **제공 자료의 한계** — 강의록과 전사본 모두 이 정의를 다루지 않음."
    ) == 1


def test_render_markdown_does_not_emit_forbidden_answer_callouts():
    """Using check or abstract callouts in answers violates the answer contract."""
    markdown = yama_word_obsidian.render_markdown(render_ir(), valid_answer_document())

    assert "[!check]" not in markdown
    assert "[!answer]- [!abstract]" not in markdown


def test_render_markdown_keeps_other_sections_separate_and_omits_unknown_professor():
    """Merging sections or printing an unknown professor changes the source structure."""
    ir = render_ir()
    ir["sections"][0]["current"] = "unknown"
    ir["sections"].append(
        {"kind": "other", "topic": "별도 참고", "current": "송창화", "questions": []}
    )

    markdown = yama_word_obsidian.render_markdown(ir, valid_answer_document())

    assert "## 멸균과 소독\n" in markdown
    assert "## 멸균과 소독 (unknown 교수님)" not in markdown
    assert "## 별도 참고\n" in markdown


def test_emit_markdown_copies_referenced_attachment_bytes(tmp_path):
    """Leaving attachments behind or changing their bytes breaks the wiki-link."""
    ir = render_ir()
    work_root = tmp_path / "work"
    source_image = work_root / "동봉 이미지" / "base_001.png"
    source_image.parent.mkdir(parents=True)
    source_image.write_bytes(PNG_1X1)
    ir["meta"]["work_root"] = str(work_root)
    ir["sections"][0]["questions"][0]["body"].append(
        {"kind": "image", "path": "동봉 이미지/base_001.png"}
    )
    out_path = tmp_path / "out" / "questions.md"

    assert yama_word_obsidian.emit_markdown(ir, valid_answer_document(), out_path) == out_path
    assert "![[동봉 이미지/base_001.png]]" in out_path.read_text(encoding="utf-8")
    assert (out_path.parent / "동봉 이미지" / "base_001.png").read_bytes() == PNG_1X1


def test_emit_markdown_preserves_same_root_attachment_without_self_copy(tmp_path):
    """An output inside the work root must keep its source image instead of copying onto itself."""
    ir = render_ir()
    work_root = tmp_path / "work"
    source_image = work_root / "동봉 이미지" / "base_001.png"
    source_image.parent.mkdir(parents=True)
    source_image.write_bytes(PNG_1X1)
    ir["meta"]["work_root"] = str(work_root)
    ir["sections"][0]["questions"][0]["body"].append(
        {"kind": "image", "path": "동봉 이미지/base_001.png"}
    )
    out_path = work_root / "bank.md"

    assert yama_word_obsidian.emit_markdown(ir, valid_answer_document(), out_path) == out_path
    assert out_path.is_file()
    assert source_image.read_bytes() == PNG_1X1


def test_emit_markdown_rejects_missing_attachment_without_writing_output(tmp_path):
    """Writing Markdown with a broken referenced image is a failed emission."""
    ir = render_ir()
    ir["meta"]["work_root"] = str(tmp_path / "work")
    ir["sections"][0]["questions"][0]["body"].append(
        {"kind": "image", "path": "동봉 이미지/base_001.png"}
    )
    out_path = tmp_path / "out" / "questions.md"

    with pytest.raises(yama_word_obsidian.SkillInputError):
        yama_word_obsidian.emit_markdown(ir, valid_answer_document(), out_path)
    assert not out_path.exists()


def test_emit_cli_writes_output_and_prints_compact_ok_json(tmp_path, capsys):
    """A successful emit must expose its absolute output path to automation."""
    ir = render_ir()
    questions_path = tmp_path / "questions.json"
    answers_path = tmp_path / "answers.json"
    out_path = tmp_path / "out" / "questions.md"
    write_bound_questions(
        questions_path,
        ir,
        tmp_path / "source.docx",
        tmp_path,
    )
    answers_path.write_text(json.dumps(valid_answer_document()), encoding="utf-8")

    result = yama_word_obsidian.main(
        ["emit", "--questions", str(questions_path), "--answers", str(answers_path), "--out", str(out_path)]
    )

    assert result == 0
    assert capsys.readouterr().out == json.dumps(
        {"verdict": "OK", "output": str(out_path.resolve())},
        ensure_ascii=False,
        separators=(",", ":"),
    ) + "\n"
    assert out_path.is_file()


def test_render_markdown_does_not_mutate_ir_or_answers():
    """Sorting or building answer output must not alter reusable validated inputs."""
    ir = render_ir()
    answers = valid_answer_document()
    ir_before = copy.deepcopy(ir)
    answers_before = copy.deepcopy(answers)

    yama_word_obsidian.render_markdown(ir, answers, "year-desc")

    assert ir == ir_before
    assert answers == answers_before


def test_validate_answers_rejects_newline_warning_callout_injection():
    """A warning newline could otherwise introduce an unapproved nested callout."""
    answers = valid_answer_document()
    answers["answers"][0]["coverage"] = "partial"
    answers["answers"][0]["warning"] = "근거 충돌\n[!check] 위조된 확인"

    issues = yama_word_obsidian.validate_answers(valid_objective_ir(), answers)

    assert "multiline_field" in issue_codes(issues, "q001")


@pytest.mark.parametrize(
    "scalar",
    ["comment", "evidence", "choice", "essay"],
)
def test_validate_answers_rejects_representative_multiline_rendered_scalars(scalar):
    """Allowing a newline in any rendered scalar would let it escape its callout depth."""
    ir = valid_objective_ir()
    answers = valid_answer_document()
    injected = "안전한 내용\n[!check] 위조된 확인"
    if scalar == "comment":
        answers["comment_lines"][0] = "**수업 주제** — " + injected
        qid = "document"
    elif scalar == "evidence":
        answers["answers"][0]["lecture_evidence"][0]["text"] = injected
        qid = "q001"
    elif scalar == "choice":
        answers["answers"][0]["choices"][0]["explanation"] = injected
        qid = "q001"
    else:
        ir["sections"][0]["questions"][0]["type"] = "서술형"
        answers["answers"][0]["type"] = "서술형"
        answers["answers"][0]["essay_lines"] = [injected]
        qid = "q001"

    codes = issue_codes(yama_word_obsidian.validate_answers(ir, answers), qid)

    assert "multiline_field" in codes
    if scalar == "evidence":
        assert "invalid_evidence" in codes
        assert "evidence_required" in codes


def test_render_markdown_rejects_newline_warning_before_it_can_inject_callout():
    """Rendering an invalid warning must fail instead of emitting its injected callout."""
    answers = valid_answer_document()
    answers["answers"][0]["coverage"] = "partial"
    answers["answers"][0]["warning"] = "근거 충돌\n[!check] 위조된 확인"

    with pytest.raises(yama_word_obsidian.SkillInputError):
        yama_word_obsidian.render_markdown(render_ir(), answers)


def test_emit_cli_checks_multiline_warning_without_creating_markdown(tmp_path, capsys):
    """Emit must stop at validation before a newline-bearing warning reaches disk."""
    questions_path = tmp_path / "questions.json"
    answers_path = tmp_path / "answers.json"
    out_path = tmp_path / "out" / "questions.md"
    write_bound_questions(
        questions_path,
        render_ir(),
        tmp_path / "source.docx",
        tmp_path,
    )
    answers = valid_answer_document()
    answers["answers"][0]["coverage"] = "partial"
    answers["answers"][0]["warning"] = "근거 충돌\n[!check] 위조된 확인"
    answers_path.write_text(json.dumps(answers), encoding="utf-8")

    result = yama_word_obsidian.main(
        ["emit", "--questions", str(questions_path), "--answers", str(answers_path), "--out", str(out_path)]
    )

    output = json.loads(capsys.readouterr().out)
    assert result == 1
    assert output["verdict"] == "CHECK"
    assert "multiline_field" in issue_codes(output["issues"], "q001")
    assert not out_path.exists()


@pytest.mark.parametrize(
    ("scalar", "expected_qid", "field"),
    [
        ("topic", "document", "sections[0].topic"),
        ("current", "document", "sections[0].current"),
        ("question_type", "q001", "type"),
        ("stem", "q001", "stem"),
        ("body_text", "q001", "body[0].text"),
        ("image_path", "q001", "body[2].path"),
        ("answer_type", "q001", "type"),
    ],
)
def test_validate_answers_rejects_multiline_rendered_ir_and_final_type(
    scalar, expected_qid, field
):
    """A newline in any rendered IR or final-type scalar can escape Markdown quoting."""
    ir = render_ir()
    answers = valid_answer_document()
    injected = "안전한 내용\n[!check] 위조된 확인"
    question = ir["sections"][0]["questions"][0]
    if scalar == "topic":
        ir["sections"][0]["topic"] = injected
    elif scalar == "current":
        ir["sections"][0]["current"] = injected
    elif scalar == "question_type":
        question["type"] = injected
    elif scalar == "stem":
        question["stem"] = injected
    elif scalar == "body_text":
        question["body"][0]["text"] = injected
    elif scalar == "image_path":
        question["body"].append({"kind": "image", "path": injected})
    else:
        answers["answers"][0]["type"] = injected

    issues = yama_word_obsidian.validate_answers(ir, answers)

    assert any(
        issue["qid"] == expected_qid
        and issue["code"] == "multiline_field"
        and field in issue["detail"]
        for issue in issues
    )


def test_render_markdown_rejects_multiline_body_text_instead_of_splitting_it():
    """A body-text newline must fail validation rather than become an extra quote line."""
    ir = render_ir()
    ir["sections"][0]["questions"][0]["body"][0]["text"] = "① 안전\n[!check] 위조된 확인"

    with pytest.raises(yama_word_obsidian.SkillInputError):
        yama_word_obsidian.render_markdown(ir, valid_answer_document())


def test_emit_markdown_prevalidates_multiline_ir_before_copying_attachments(tmp_path):
    """Any multiline IR issue must leave both Markdown and destination attachments absent."""
    ir = render_ir()
    work_root = tmp_path / "work"
    source_image = work_root / "동봉 이미지" / "base_001.png"
    source_image.parent.mkdir(parents=True)
    source_image.write_bytes(PNG_1X1)
    ir["meta"]["work_root"] = str(work_root)
    question = ir["sections"][0]["questions"][0]
    question["stem"] = "피부 소독\n[!check] 위조된 확인"
    question["body"].append({"kind": "image", "path": "동봉 이미지/base_001.png"})
    out_path = tmp_path / "out" / "questions.md"

    with pytest.raises(yama_word_obsidian.SkillInputError):
        yama_word_obsidian.emit_markdown(ir, valid_answer_document(), out_path)
    assert not out_path.exists()
    assert not (out_path.parent / "동봉 이미지" / "base_001.png").exists()


def qc_ir():
    """Two immutable questions make order, count, and image checks observable."""
    ir = render_ir()
    ir["meta"]["work_root"] = str(Path.cwd().resolve())
    ir["sections"][0]["questions"][0]["body"].append(
        {"kind": "image", "path": "동봉 이미지/base_001.png"}
    )
    ir["sections"][0]["questions"].append(
        {
            "qid": "q002",
            "type": "객관식",
            "years": [24],
            "word_order": 1,
            "stem": "고압증기멸균의 조건은?",
            "body": [
                {"kind": "text", "text": "① 121℃"},
                {"kind": "text", "text": "② 60℃"},
            ],
        }
    )
    return ir


def qc_answers():
    """Return answers whose choice text is independently fixed by qc_ir()."""
    answers = valid_answer_document()
    answers["answers"][0].update(
        {"coverage": "partial", "warning": "제공 자료의 근거가 일부 누락됨."}
    )
    second = copy.deepcopy(answers["answers"][0])
    second.update(
        {
            "qid": "q002",
            "correct_text": "121℃",
            "answer_overview": "121℃에서 15분간 시행함.",
            "choices": [
                {
                    "marker": "①",
                    "verdict": "O",
                    "label": "121℃",
                    "explanation": "고압증기멸균의 표준 조건임.",
                },
                {
                    "marker": "②",
                    "verdict": "X",
                    "label": "60℃",
                    "explanation": "표준 고압증기멸균 조건보다 낮음.",
                },
            ],
        }
    )
    answers["answers"].append(second)
    return answers


def drop_choice_2(markdown):
    return markdown.replace("> ② Ethylene oxide\n", "", 1)


def add_question_body_line(markdown):
    return markdown.replace("> ① Chlorhexidine\n", "> ① Chlorhexidine\n> 없던 본문\n", 1)


def swap_first_two_questions(markdown):
    parts = markdown.split("\n---\n")
    assert len(parts) >= 3
    parts[1], parts[2] = parts[2], parts[1]
    return "\n---\n".join(parts)


def remove_first_answer(markdown):
    start = markdown.index("\n> [!answer]- 해설")
    end = markdown.find("\n---\n", start)
    if end == -1:
        end = len(markdown)
    return markdown[:start] + markdown[end:]


def remove_first_tip(markdown):
    return markdown.replace("> > [!tip] 답안\n", "", 1)


def break_warning_tip_separator(markdown):
    return markdown.replace("\n>\n> > [!tip] 답안", "\n> >\n> > [!tip] 답안", 1)


def insert_forbidden_check_callout(markdown):
    return markdown.replace(
        "> > [!tip] 답안",
        "> > [!check] 핵심 키워드\n> > 소독\n>\n> > [!tip] 답안",
        1,
    )


def change_copyright_owner(markdown):
    return markdown.replace("**KAISTUDY**", "**변조됨**", 1)


def remove_required_warning(markdown):
    return markdown.replace(
        "> > [!warning] 주의\n> > 제공 자료의 근거가 일부 누락됨.\n>\n",
        "",
        1,
    )


def remove_objective_choice_explanation(markdown):
    return markdown.replace(
        "> > - ① (O) **Chlorhexidine** — 세포막을 손상시키고 잔류 효과가 있음.\n",
        "",
        1,
    )


def reorder_question_body_lines(markdown):
    original = (
        "> ① Chlorhexidine\n"
        "> ② Ethylene oxide\n"
        "> ![[동봉 이미지/base_001.png]]\n"
    )
    reordered = (
        "> ![[동봉 이미지/base_001.png]]\n"
        "> ② Ethylene oxide\n"
        "> ① Chlorhexidine\n"
    )
    assert original in markdown
    return markdown.replace(original, reordered, 1)


@pytest.mark.parametrize(
    ("mutator", "code"),
    [
        (drop_choice_2, "question_text_loss"),
        (add_question_body_line, "question_text_added"),
        (swap_first_two_questions, "question_order"),
        (remove_first_answer, "answer_count"),
        (remove_first_tip, "missing_tip"),
        (break_warning_tip_separator, "child_callout_separator"),
        (insert_forbidden_check_callout, "forbidden_callout"),
        (change_copyright_owner, "canonical_output_mismatch"),
        (remove_required_warning, "canonical_output_mismatch"),
        (remove_objective_choice_explanation, "canonical_output_mismatch"),
        (reorder_question_body_lines, "question_text_order"),
    ],
)
def test_qc_catches_mutations(mutator, code):
    """Each listed Markdown mutation must yield its precise QC issue code."""
    markdown = yama_word_obsidian.render_markdown(qc_ir(), qc_answers())

    report = yama_word_obsidian.run_qc(qc_ir(), qc_answers(), mutator(markdown), "word")

    assert report["verdict"] == "CHECK"
    assert code in {issue["code"] for issue in report["issues"]}


@pytest.mark.parametrize(
    "line_prefix",
    ["> > **제공 자료의 한계**", "> > 출처:"],
)
def test_qc_catches_removed_textbook_provenance(line_prefix):
    """Removing limitation or textbook source text must invalidate canonical output."""
    ir = qc_ir()
    answers = qc_answers()
    answer = answers["answers"][0]
    answer.update(
        {
            "standard_textbook_used": True,
            "limitation": "내부 자료에 ② 판별 근거가 없음.",
            "textbook_supplement": "표준 분류 기준을 적용함.",
            "textbook_source": "표준 미생물학 교과서 — 멸균 단원",
        }
    )
    markdown = yama_word_obsidian.render_markdown(ir, answers)
    mutated_lines = [line for line in markdown.splitlines() if not line.startswith(line_prefix)]

    report = yama_word_obsidian.run_qc(
        ir, answers, "\n".join(mutated_lines) + "\n", "word"
    )

    assert report["verdict"] == "CHECK"
    assert "canonical_output_mismatch" in issue_codes(report["issues"])


def test_qc_accepts_pristine_markdown_with_exact_counts_order_and_image():
    """Any parser drift in an untouched emitted bank is a QC false positive."""
    ir = qc_ir()
    markdown = yama_word_obsidian.render_markdown(ir, qc_answers())

    report = yama_word_obsidian.run_qc(ir, qc_answers(), markdown, "word")

    assert report["verdict"] == "OK"
    assert report["counts"] == {
        "ir_questions": 2,
        "md_questions": 2,
        "images_ir": 1,
        "images_md": 1,
        "shared_stems_ir": 0,
        "shared_stems_md": 0,
    }
    assert report["issues"] == []
    assert Path(report["work_root"]).is_absolute()


def test_qc_accepts_two_consecutive_complete_answer_tips_without_cross_block_state():
    """A preceding answer's tip must not make the next complete answer malformed."""
    ir = qc_ir()
    answers = qc_answers()
    for answer in answers["answers"]:
        answer["coverage"] = "complete"
        answer["warning"] = ""

    report = yama_word_obsidian.run_qc(ir, answers, yama_word_obsidian.render_markdown(ir, answers), "word")

    assert report["verdict"] == "OK"
    assert report["issues"] == []


def test_qc_catches_year_desc_stable_tie_reordering():
    """Changing Word order within equal latest-year questions breaks stable year-desc output."""
    ir = qc_ir()
    ir["sections"][0]["questions"][0]["years"] = [25]
    ir["sections"][0]["questions"][1]["years"] = [25, 24]
    markdown = yama_word_obsidian.render_markdown(ir, qc_answers(), "year-desc")

    report = yama_word_obsidian.run_qc(
        ir, qc_answers(), swap_first_two_questions(markdown), "year-desc"
    )

    assert "question_order" in issue_codes(report["issues"])


def test_parse_markdown_questions_recovers_headers_bodies_sections_and_answers():
    """Treating answer callout lines as question body corrupts immutable comparison."""
    markdown = yama_word_obsidian.render_markdown(qc_ir(), qc_answers())

    reparsed = yama_word_obsidian.parse_markdown_questions(markdown)

    assert reparsed == [
        {
            "type": "객관식",
            "years": [25, 23],
            "source_history": "25년 · 23년",
            "shared_stem": None,
            "body_lines": [
                "피부 소독에 적합한 것은?",
                "① Chlorhexidine",
                "② Ethylene oxide",
                "![[동봉 이미지/base_001.png]]",
            ],
            "output_position": 0,
            "section": "멸균과 소독 (송창화 교수님)",
            "has_answer": True,
        },
        {
            "type": "객관식",
            "years": [24],
            "source_history": "24년",
            "shared_stem": None,
            "body_lines": ["고압증기멸균의 조건은?", "① 121℃", "② 60℃"],
            "output_position": 1,
            "section": "멸균과 소독 (송창화 교수님)",
            "has_answer": True,
        },
    ]


def test_qc_cli_writes_report_and_returns_nonzero_for_changed_markdown(tmp_path):
    """Automation must see a nonzero exit and persisted report for a broken bank."""
    ir = qc_ir()
    questions_path = tmp_path / "questions.json"
    answers_path = tmp_path / "answers.json"
    markdown_path = tmp_path / "bank.md"
    report_path = tmp_path / "qc_report.json"
    ir = write_bound_questions(
        questions_path,
        ir,
        tmp_path / "source.docx",
        tmp_path,
    )
    answers_path.write_text(json.dumps(qc_answers()), encoding="utf-8")
    markdown_path.write_text(drop_choice_2(yama_word_obsidian.render_markdown(ir, qc_answers())), encoding="utf-8")

    result = yama_word_obsidian.main(
        [
            "qc", "--questions", str(questions_path), "--answers", str(answers_path),
            "--md", str(markdown_path), "--report", str(report_path),
        ]
    )

    assert result == 1
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["verdict"] == "CHECK"
    assert "question_text_loss" in issue_codes(report["issues"])


def test_cleanup_rejects_unbound_ok_report_and_preserves_every_file(tmp_path):
    """A forged minimal OK report must not authorize deletion of pipeline-named files."""
    work_dir = tmp_path / "pipeline-work"
    attachments = work_dir / "동봉 이미지"
    attachments.mkdir(parents=True)
    final_markdown = work_dir / "bank.md"
    final_markdown.write_text("![[동봉 이미지/base_001.png]]\n", encoding="utf-8")
    (attachments / "base_001.png").write_bytes(PNG_1X1)
    internal_json = work_dir / "questions.json"
    internal_json.write_text("{}", encoding="utf-8")
    answers_json = work_dir / "answers.json"
    answers_json.write_text("{}", encoding="utf-8")
    nested_sentinel = work_dir / "nested" / "questions.json"
    nested_sentinel.parent.mkdir()
    nested_sentinel.write_text("keep", encoding="utf-8")
    nested_temporary = work_dir / "nested" / "temporary-extract.bin"
    nested_temporary.write_bytes(b"keep")
    report_path = work_dir / "qc_report.json"
    report_path.write_text(
        json.dumps({"verdict": "OK", "work_root": str(work_dir.resolve())}),
        encoding="utf-8",
    )

    assert yama_word_obsidian.main(
        ["cleanup", "--work-dir", str(work_dir), "--qc-report", str(report_path)]
    ) == 1
    assert final_markdown.is_file()
    assert (attachments / "base_001.png").is_file()
    assert internal_json.exists()
    assert answers_json.exists()
    assert report_path.exists()
    assert nested_sentinel.is_file()
    assert nested_temporary.is_file()


def test_cleanup_refuses_descendant_of_recorded_work_root(tmp_path):
    """A descendant can never impersonate the exact parser-recorded work directory."""
    work_dir = tmp_path / "pipeline-work"
    work_dir.mkdir()
    descendant = work_dir / "nested"
    descendant.mkdir()
    sentinel = descendant / "questions.json"
    sentinel.write_text("{}", encoding="utf-8")
    report_path = work_dir / "qc_report.json"
    report_path.write_text(
        json.dumps({"verdict": "OK", "work_root": str(work_dir.resolve())}),
        encoding="utf-8",
    )

    assert yama_word_obsidian.main(
        ["cleanup", "--work-dir", str(descendant), "--qc-report", str(report_path)]
    ) == 1
    assert sentinel.is_file()


def test_cleanup_rejects_current_user_home_without_deleting():
    """The current user profile is broad even when a forged report names it exactly."""
    home = Path.home().resolve()

    with pytest.raises(yama_word_obsidian.SkillInputError, match="root-like"):
        yama_word_obsidian._cleanup_work_dir(
            home, {"verdict": "OK", "work_root": str(home)}
        )


def test_cli_round_trip_parse_validate_emit_qc_and_exact_root_cleanup(tmp_path):
    """An OK report from the normal pipeline must authorize only its exact work directory."""
    docx_path = tmp_path / "questions.docx"
    work_dir = tmp_path / "work"
    out_path = tmp_path / "out" / "bank.md"
    report_path = work_dir / "qc_report.json"
    write_question_docx(docx_path)
    command = [sys.executable, str(SCRIPT_PATH)]

    parsed = subprocess.run(
        command + ["parse", "--docx", str(docx_path), "--work-dir", str(work_dir)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert parsed.returncode == 0, parsed.stderr
    questions = json.loads((work_dir / "questions.json").read_text(encoding="utf-8"))
    answers = qc_answers()
    (work_dir / "answers.json").write_text(json.dumps(answers), encoding="utf-8")

    for arguments in (
        ["validate-answers", "--questions", str(work_dir / "questions.json"), "--answers", str(work_dir / "answers.json")],
        ["emit", "--questions", str(work_dir / "questions.json"), "--answers", str(work_dir / "answers.json"), "--out", str(out_path)],
        ["qc", "--questions", str(work_dir / "questions.json"), "--answers", str(work_dir / "answers.json"), "--md", str(out_path), "--report", str(report_path)],
    ):
        completed = subprocess.run(command + arguments, capture_output=True, text=True, check=False)
        assert completed.returncode == 0, completed.stderr
    assert json.loads(report_path.read_text(encoding="utf-8"))["verdict"] == "OK"
    assert questions["meta"]["n_questions"] == 2
    cleaned = subprocess.run(
        command + ["cleanup", "--work-dir", str(work_dir), "--qc-report", str(report_path)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert cleaned.returncode == 0, cleaned.stderr
    assert out_path.is_file()
    assert not (work_dir / "questions.json").exists()
    assert not (work_dir / "answers.json").exists()
    assert not report_path.exists()


def test_cli_legacy_image_word_stops_after_inventory_and_preserves_sources(tmp_path):
    """A legacy image Word cannot become an approved explanation bank."""
    docx_path = tmp_path / "questions.docx"
    work_dir = tmp_path / "work"
    out_path = tmp_path / "out" / "bank.md"
    write_question_docx(docx_path, include_image=True)
    command = [sys.executable, str(SCRIPT_PATH)]
    child_env = os.environ.copy()
    child_env["PYTHONUTF8"] = "1"

    parsed = subprocess.run(
        command + ["parse", "--docx", str(docx_path), "--work-dir", str(work_dir)],
        capture_output=True,
        encoding="utf-8",
        env=child_env,
        check=False,
    )
    assert parsed.returncode == 1, parsed.stderr
    assert json.loads(parsed.stdout)["verdict"] == "CHECK"
    source_image = work_dir / "동봉 이미지" / "questions_001.png"
    assert source_image.read_bytes() == PNG_1X1
    assert (work_dir / "shared-photos.inventory.json").is_file()
    (work_dir / "answers.json").write_text(json.dumps(qc_answers()), encoding="utf-8")
    completed = subprocess.run(
        command + ["emit", "--questions", str(work_dir / "questions.json"), "--answers", str(work_dir / "answers.json"), "--out", str(out_path)],
        capture_output=True,
        encoding="utf-8",
        env=child_env,
        check=False,
    )

    assert completed.returncode == 1
    assert json.loads(completed.stdout)["issues"][0]["code"] == "photo_review_required"
    assert not out_path.exists()
    assert source_image.read_bytes() == PNG_1X1
    assert (work_dir / "questions.json").exists()
    assert (work_dir / "answers.json").exists()


def run_cli(arguments):
    return subprocess.run(
        [sys.executable, str(SCRIPT_PATH), *arguments],
        capture_output=True,
        encoding="utf-8",
        env={**os.environ, "PYTHONUTF8": "1"},
        check=False,
    )


def prepare_bound_pipeline(tmp_path, *, include_image=False):
    docx_path = tmp_path / "questions.docx"
    work_dir = tmp_path / "work"
    out_path = tmp_path / "out" / "bank.md"
    report_path = work_dir / "qc_report.json"
    write_question_docx(docx_path, include_image=include_image)
    if include_image:
        # This branch sets up only the lower-level symlink/junction cleanup tests.
        # The real subprocess review gate is covered by the legacy CHECK test above.
        ir = yama_word_obsidian.parse_docx(docx_path, work_dir)
        answers_path = work_dir / "answers.json"
        answers_path.write_text(json.dumps(qc_answers(), ensure_ascii=False), encoding="utf-8")
        yama_word_obsidian.emit_markdown(ir, qc_answers(), out_path)
        report = yama_word_obsidian.run_qc(ir, qc_answers(), out_path.read_text(encoding="utf-8"), "year-desc")
        yama_word_obsidian._augment_qc_report(report, ir, qc_answers(), work_dir / "questions.json",
                                             answers_path, out_path, report_path)
        report_path.write_text(json.dumps(report, ensure_ascii=False), encoding="utf-8")
        return docx_path, work_dir, out_path, report_path
    parsed = run_cli(["parse", "--docx", str(docx_path), "--work-dir", str(work_dir)])
    assert parsed.returncode == 0, parsed.stderr
    (work_dir / "answers.json").write_text(
        json.dumps(qc_answers(), ensure_ascii=False), encoding="utf-8"
    )
    for arguments in (
        [
            "validate-answers",
            "--questions",
            str(work_dir / "questions.json"),
            "--answers",
            str(work_dir / "answers.json"),
        ],
        [
            "emit",
            "--questions",
            str(work_dir / "questions.json"),
            "--answers",
            str(work_dir / "answers.json"),
            "--out",
            str(out_path),
        ],
        [
            "qc",
            "--questions",
            str(work_dir / "questions.json"),
            "--answers",
            str(work_dir / "answers.json"),
            "--md",
            str(out_path),
            "--report",
            str(report_path),
        ],
    ):
        completed = run_cli(arguments)
        assert completed.returncode == 0, completed.stdout + completed.stderr
    return docx_path, work_dir, out_path, report_path


def test_cli_rejects_changed_source_docx_after_parse(tmp_path):
    """Downstream commands must stop when the authoritative Word bytes change."""
    docx_path = tmp_path / "questions.docx"
    work_dir = tmp_path / "work"
    write_question_docx(docx_path)
    assert run_cli(["parse", "--docx", str(docx_path), "--work-dir", str(work_dir)]).returncode == 0
    (work_dir / "answers.json").write_text(
        json.dumps(qc_answers(), ensure_ascii=False), encoding="utf-8"
    )
    docx_path.write_bytes(docx_path.read_bytes() + b"changed")

    completed = run_cli(
        [
            "validate-answers",
            "--questions",
            str(work_dir / "questions.json"),
            "--answers",
            str(work_dir / "answers.json"),
        ]
    )

    assert completed.returncode == 1
    assert "source_digest_mismatch" in issue_codes(json.loads(completed.stdout)["issues"])


def test_cli_rejects_questions_json_changed_without_digest_update(tmp_path):
    """An accidental IR edit must fail its source-bound canonical digest gate."""
    docx_path = tmp_path / "questions.docx"
    work_dir = tmp_path / "work"
    write_question_docx(docx_path)
    assert run_cli(["parse", "--docx", str(docx_path), "--work-dir", str(work_dir)]).returncode == 0
    questions_path = work_dir / "questions.json"
    ir = json.loads(questions_path.read_text(encoding="utf-8"))
    ir["sections"][0]["questions"][0]["stem"] = "accidental edit"
    questions_path.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
    (work_dir / "answers.json").write_text(
        json.dumps(qc_answers(), ensure_ascii=False), encoding="utf-8"
    )

    completed = run_cli(
        [
            "validate-answers",
            "--questions",
            str(questions_path),
            "--answers",
            str(work_dir / "answers.json"),
        ]
    )

    assert completed.returncode == 1
    assert "ir_digest_mismatch" in issue_codes(json.loads(completed.stdout)["issues"])


def test_qc_report_binds_source_ir_answers_and_both_markdown_digests(tmp_path):
    """Cleanup must have immutable digests for every artifact it later destroys around."""
    _, _, _, report_path = prepare_bound_pipeline(tmp_path)

    report = json.loads(report_path.read_text(encoding="utf-8"))

    assert set(report["digests"]) == {
        "source_docx_sha256",
        "ir_sha256",
        "answers_sha256",
        "canonical_markdown_sha256",
        "output_markdown_sha256",
        "questions_file_sha256",
        "answers_file_sha256",
    }
    assert report["paths"]["questions_json"] == str(
        (tmp_path / "work" / "questions.json").resolve()
    )
    assert report["sort_mode"] == "year-desc"
    assert report["min_year"] is None


@pytest.mark.parametrize("artifact", ["answers", "output"])
def test_cleanup_rejects_post_qc_artifact_changes_without_partial_deletion(tmp_path, artifact):
    """A post-QC answer or output edit must invalidate cleanup before its first unlink."""
    _, work_dir, out_path, report_path = prepare_bound_pipeline(tmp_path)
    if artifact == "answers":
        answers_path = work_dir / "answers.json"
        answers = json.loads(answers_path.read_text(encoding="utf-8"))
        answers["comment_lines"][0] = "**수업 주제** — QC 뒤 변경"
        answers_path.write_text(json.dumps(answers, ensure_ascii=False), encoding="utf-8")
    else:
        out_path.write_text(out_path.read_text(encoding="utf-8") + "변경\n", encoding="utf-8")

    completed = run_cli(
        ["cleanup", "--work-dir", str(work_dir), "--qc-report", str(report_path)]
    )

    assert completed.returncode == 1
    assert (work_dir / "questions.json").is_file()
    assert (work_dir / "answers.json").is_file()
    assert report_path.is_file()
    assert out_path.is_file()


def test_cleanup_malformed_image_report_deletes_nothing(tmp_path):
    """All image entries must be validated before any JSON file is removed."""
    _, work_dir, out_path, report_path = prepare_bound_pipeline(tmp_path)
    report = json.loads(report_path.read_text(encoding="utf-8"))
    report["work_images"] = [{"not": "a path"}]
    report_path.write_text(json.dumps(report, ensure_ascii=False), encoding="utf-8")

    completed = run_cli(
        ["cleanup", "--work-dir", str(work_dir), "--qc-report", str(report_path)]
    )

    assert completed.returncode == 1
    assert (work_dir / "questions.json").is_file()
    assert (work_dir / "answers.json").is_file()
    assert report_path.is_file()
    assert out_path.is_file()


def test_cleanup_rejects_symlinked_work_image_without_touching_external_file(tmp_path):
    """A symlink must not redirect cleanup outside the physical work root."""
    _, work_dir, _, report_path = prepare_bound_pipeline(tmp_path, include_image=True)
    source = work_dir / "동봉 이미지" / "questions_001.png"
    external = tmp_path / "external.png"
    external.write_bytes(source.read_bytes())
    source.unlink()
    try:
        source.symlink_to(external)
    except OSError as error:
        pytest.skip(f"file symlink creation unavailable: {error}")

    completed = run_cli(
        ["cleanup", "--work-dir", str(work_dir), "--qc-report", str(report_path)]
    )

    assert completed.returncode == 1
    assert external.is_file()
    assert (work_dir / "questions.json").is_file()


@pytest.mark.skipif(sys.platform != "win32", reason="Windows junction semantics only")
def test_cleanup_rejects_windows_junctioned_work_image_root(tmp_path):
    """A Windows junction must not redirect image verification or deletion."""
    if not hasattr(os.path, "isjunction"):
        pytest.skip("os.path.isjunction is unavailable on this Python")
    _, work_dir, _, report_path = prepare_bound_pipeline(tmp_path, include_image=True)
    image_root = work_dir / "동봉 이미지"
    external_root = tmp_path / "external-images"
    external_root.mkdir()
    shutil.copyfile(image_root / "questions_001.png", external_root / "questions_001.png")
    (image_root / "questions_001.png").unlink()
    image_root.rmdir()
    created = subprocess.run(
        ["cmd", "/c", "mklink", "/J", str(image_root), str(external_root)],
        capture_output=True,
        encoding="utf-8",
        check=False,
    )
    if created.returncode != 0:
        pytest.skip(f"junction creation unavailable: {created.stderr or created.stdout}")
    try:
        completed = run_cli(
            ["cleanup", "--work-dir", str(work_dir), "--qc-report", str(report_path)]
        )
        assert completed.returncode == 1
        assert (external_root / "questions_001.png").is_file()
        assert (work_dir / "questions.json").is_file()
    finally:
        os.rmdir(image_root)


def test_emit_stages_all_files_before_preserving_existing_output_on_copy_failure(
    tmp_path, monkeypatch
):
    """A pre-finalization image failure must leave old output and no new attachment behind."""
    ir = render_ir()
    work_root = tmp_path / "work"
    source = work_root / "동봉 이미지" / "base_001.png"
    source.parent.mkdir(parents=True)
    source.write_bytes(PNG_1X1)
    ir["meta"]["work_root"] = str(work_root)
    ir["sections"][0]["questions"][0]["body"].append(
        {"kind": "image", "path": "동봉 이미지/base_001.png"}
    )
    output = tmp_path / "out" / "bank.md"
    output.parent.mkdir()
    output.write_text("old output", encoding="utf-8")

    def fail_copy(*_args, **_kwargs):
        raise OSError("simulated image copy failure")

    monkeypatch.setattr(shutil, "copyfile", fail_copy)

    with pytest.raises(yama_word_obsidian.SkillInputError, match="emit"):
        yama_word_obsidian.emit_markdown(ir, valid_answer_document(), output)
    assert output.read_text(encoding="utf-8") == "old output"
    assert not (output.parent / "동봉 이미지" / "base_001.png").exists()
    assert not list(output.parent.glob(".yama-emit-*"))


def test_emit_cli_reports_compact_check_without_argparse_usage_on_io_failure(tmp_path):
    """Operational emit errors must stay compact and machine-readable."""
    questions_path = tmp_path / "questions.json"
    answers_path = tmp_path / "answers.json"
    write_bound_questions(
        questions_path, render_ir(), tmp_path / "source.docx", tmp_path
    )
    answers_path.write_text(json.dumps(valid_answer_document()), encoding="utf-8")
    blocking_parent = tmp_path / "not-a-directory"
    blocking_parent.write_text("block", encoding="utf-8")

    completed = run_cli(
        [
            "emit",
            "--questions",
            str(questions_path),
            "--answers",
            str(answers_path),
            "--out",
            str(blocking_parent / "bank.md"),
        ]
    )

    assert completed.returncode == 1
    assert "usage:" not in completed.stderr.lower()
    assert json.loads(completed.stdout)["verdict"] == "CHECK"


SHARED_STEM_LABEL_TEXT = "공통지문 — 25본1 Q.5~7  (원문: 25본1 Q.5)"
SHARED_STEM_BODY_TEXT = "30세 남자가 노란색 고름을 주소로 병원에 왔다."


def write_shared_stem_docx(path):
    """A 공통지문 box lives in a table, which document.paragraphs never yields."""
    document = Document()
    add_paragraph(document, "미생물학 1차 기출 야마", size=16, centered=True)
    add_paragraph(document, "멸균과 소독 (송창화 교수님)", size=12, centered=True)
    add_paragraph(document, "멸균과 소독 — 송창화", bold=True, size=13)
    first = add_paragraph(document, "[25,23] 피부 소독에 적합한 것은?", bold=True, size=12)
    add_paragraph(document, "① Chlorhexidine", indent=True)
    add_paragraph(document, "② Ethylene oxide", indent=True)
    add_paragraph(document, "[24] 고압증기멸균의 조건은?", bold=True, size=12)
    add_paragraph(document, "① 121℃", indent=True)
    add_paragraph(document, "② 60℃", indent=True)
    table = document.add_table(rows=1, cols=1)
    cell_paragraph = table.cell(0, 0).paragraphs[0]
    cell_paragraph.add_run(f"{SHARED_STEM_LABEL_TEXT}\n{SHARED_STEM_BODY_TEXT}")
    first._p.addprevious(table._tbl)
    document.save(path)


def test_parse_docx_binds_a_shared_stem_table_to_the_question_below_it(tmp_path):
    """A set question loses its case entirely when the box table is skipped."""
    docx_path = tmp_path / "shared.docx"
    write_shared_stem_docx(docx_path)

    ir = yama_word_obsidian.parse_docx(docx_path, tmp_path / "work")

    questions = ir["sections"][0]["questions"]
    assert questions[0]["shared_stem"] == {
        "label": SHARED_STEM_LABEL_TEXT,
        "lines": [SHARED_STEM_BODY_TEXT],
    }
    assert "shared_stem" not in questions[1]
    report = json.loads((tmp_path / "work" / "parse_report.json").read_text(encoding="utf-8"))
    assert report["counts"] == {
        "sections": 1,
        "questions": 2,
        "images": 0,
        "shared_stems": 1,
    }
    assert report["warnings"] == []


def test_qc_round_trips_a_rendered_shared_stem_box(tmp_path):
    """The box must survive render and reparse, or QC silently blesses a lost case."""
    docx_path = tmp_path / "shared.docx"
    write_shared_stem_docx(docx_path)
    ir = yama_word_obsidian.parse_docx(docx_path, tmp_path / "work")
    answers = qc_answers()

    markdown = yama_word_obsidian.render_markdown(ir, answers, "word")

    assert f"> > [!quote] {SHARED_STEM_LABEL_TEXT}\n> > {SHARED_STEM_BODY_TEXT}\n>\n" in markdown
    report = yama_word_obsidian.run_qc(ir, answers, markdown, "word")
    assert report["issues"] == []
    assert report["counts"]["shared_stems_ir"] == 1
    assert report["counts"]["shared_stems_md"] == 1


def test_qc_reports_a_shared_stem_box_dropped_from_the_markdown(tmp_path):
    """Losing the box is the exact failure this feature exists to prevent."""
    docx_path = tmp_path / "shared.docx"
    write_shared_stem_docx(docx_path)
    ir = yama_word_obsidian.parse_docx(docx_path, tmp_path / "work")
    answers = qc_answers()
    markdown = yama_word_obsidian.render_markdown(ir, answers, "word")
    stripped = markdown.replace(
        f"> > [!quote] {SHARED_STEM_LABEL_TEXT}\n> > {SHARED_STEM_BODY_TEXT}\n>\n", "", 1
    )

    report = yama_word_obsidian.run_qc(ir, answers, stripped, "word")

    assert report["verdict"] == "CHECK"
    assert any(issue["code"] == "shared_stem_mismatch" for issue in report["issues"])
    assert report["counts"]["shared_stems_md"] == 0


@pytest.fixture
def unavailable_word_layout(monkeypatch):
    """Unit tests do not claim a real Word pagination measurement succeeded."""
    class LayoutWithoutWord:
        def __init__(self, document, **kwargs):
            self.document = document

        def add_block(self, start, key):
            pass

        def save(self, path):
            self.document.save(path)
            return {"verdict": "CHECK", "issues": ["Word COM unavailable"]}

    monkeypatch.setattr(yama_word_obsidian, "_new_layout", LayoutWithoutWord, raising=False)


def test_to_word_retains_leading_blank_history_notice_and_shared_stem(tmp_path, unavailable_word_layout):
    markdown = """## 부록 · 간종양 · 담도
---
> [!question] [객관식] 25년 88번 · 23년 76번
>
> > [!quote] 공통지문 — 원문 사례
> > 30세 남자가 방문하였다.
>
> **옳은 것을 고르시오.**
> *📝 병합 공시: 25·23년 선지를 함께 실었다.*
> **25·23년선지**
> ① 첫째
> ② 둘째
"""
    out = tmp_path / "questions.docx"
    result = yama_word_obsidian.build_word_from_markdown(markdown, tmp_path / "bank.md", out, "병리학 1차 기출 야마")
    document = Document(out)
    assert "[25,23] 옳은 것을 고르시오." in [p.text for p in document.paragraphs]
    assert "※ 출제 이력: 25년 88번 · 23년 76번" in [p.text for p in document.paragraphs]
    assert "📝 병합 공시: 25·23년 선지를 함께 실었다." in [p.text for p in document.paragraphs]
    assert "25·23년선지" in [p.text for p in document.paragraphs]
    assert document.tables[0].cell(0, 0).text == "공통지문 — 원문 사례\n30세 남자가 방문하였다."
    ir = yama_word_obsidian.parse_docx(out, tmp_path / "work")
    q = ir["sections"][0]["questions"][0]
    assert q["source_history"] == "25년 88번 · 23년 76번"
    assert q["shared_stem"]["lines"] == ["30세 남자가 방문하였다."]
    assert result["verdict"] == "CHECK"
    assert result["text_integrity"]["match"] is True


def test_parse_docx_keeps_image_table_labels_and_images_in_body_order(tmp_path):
    out = tmp_path / "tables.docx"
    image = tmp_path / "pixel.png"
    image.write_bytes(PNG_1X1)
    document = Document()
    add_paragraph(document, "[25,23] 사진에 해당하는 것은?", bold=True, size=10.5)
    add_paragraph(document, "① 첫째", indent=True)
    table = document.add_table(rows=1, cols=2)
    for cell, label in zip(table.rows[0].cells, ("25년 첨부", "23년 첨부")):
        cell.paragraphs[0].add_run(label).bold = True
        cell.add_paragraph().add_run().add_picture(str(image), width=Cm(8))
    add_paragraph(document, "② 둘째", indent=True)
    document.save(out)
    ir = yama_word_obsidian.parse_docx(out, tmp_path / "work")
    body = ir["sections"][0]["questions"][0]["body"]
    assert [item.get("text", "IMAGE") for item in body] == ["① 첫째", "25년 첨부", "IMAGE", "23년 첨부", "IMAGE", "② 둘째"]
    report = json.loads((tmp_path / "work" / "parse_report.json").read_text(encoding="utf-8"))
    assert report["counts"]["images"] == 2
    assert "a table without a 공통지문 label was ignored" not in report["warnings"]


STATEMENT_BOX_LINES = [
    "(가) 핵에서 증식한다.", "(나) 잠복감염을 형성한다.",
    "(다) 외피가 있다.", "(라) (미복기)",
]


def add_statement_box(document, lines=STATEMENT_BOX_LINES, *, tagged=True):
    table = document.add_table(rows=1, cols=1)
    if tagged:
        caption = OxmlElement("w:tblCaption")
        caption.set(qn("w:val"), "YamaStatementBox")
        table._tbl.tblPr.append(caption)
    cell = table.cell(0, 0)
    cell.paragraphs[0].add_run(lines[0])
    for line in lines[1:]:
        cell.add_paragraph(line)
    return table


@pytest.mark.parametrize("tagged", [True, False])
def test_parse_docx_reads_only_tagged_statement_tables_in_body_order(tmp_path, tagged):
    out = tmp_path / "statements.docx"
    document = Document()
    add_paragraph(document, "[25] 옳은 것은?", bold=True, size=10.5)
    add_paragraph(document, "보기 앞의 조건", indent=True)
    add_statement_box(document, tagged=tagged)
    add_paragraph(document, "① 가, 나, 다", indent=True)
    add_paragraph(document, "[24] 다음 문항은?", bold=True, size=10.5)
    add_paragraph(document, "① 다음 문항의 선지", indent=True)
    document.save(out)
    before = out.read_bytes()

    ir = yama_word_obsidian.parse_docx(out, tmp_path / "work")
    first, second = ir["sections"][0]["questions"]
    expected = ["보기 앞의 조건", *(STATEMENT_BOX_LINES if tagged else []), "① 가, 나, 다"]
    assert first["body"] == [{"kind": "text", "text": text} for text in expected]
    assert second["body"] == [{"kind": "text", "text": "① 다음 문항의 선지"}]
    assert all("shared_stem" not in q for q in (first, second))
    assert out.read_bytes() == before
    report = json.loads((tmp_path / "work" / "parse_report.json").read_text(encoding="utf-8"))
    assert report["counts"]["shared_stems"] == 0
    assert ("a table without a 공통지문 label was ignored" in report["warnings"]) is not tagged


def test_statement_box_caption_takes_precedence_over_shared_stem_text(tmp_path):
    out = tmp_path / "caption.docx"
    document = Document()
    add_paragraph(document, "[25] 옳은 것은?", bold=True, size=10.5)
    lines = ["공통지문이라는 원문 표현", *STATEMENT_BOX_LINES]
    add_statement_box(document, lines)
    add_paragraph(document, "[24] 다음 문항은?", bold=True, size=10.5)
    document.save(out)

    ir = yama_word_obsidian.parse_docx(out, tmp_path / "work")
    first, second = ir["sections"][0]["questions"]
    assert first["body"] == [{"kind": "text", "text": text} for text in lines]
    assert all("shared_stem" not in q for q in (first, second))


def test_statement_box_does_not_shift_later_shared_stem_binding(tmp_path):
    out = tmp_path / "shared-statements.docx"
    write_shared_stem_docx(out)
    document = Document(out)
    second = next(p for p in document.paragraphs if p.text.startswith("[24]"))
    second._p.addprevious(document.tables[0]._tbl)
    table = add_statement_box(document)
    second._p.addprevious(table._tbl)
    document.save(out)

    ir = yama_word_obsidian.parse_docx(out, tmp_path / "work")
    first, second = ir["sections"][0]["questions"]
    assert [part["text"] for part in first["body"][-4:]] == STATEMENT_BOX_LINES
    assert "shared_stem" not in first
    assert second["shared_stem"]["label"] == SHARED_STEM_LABEL_TEXT


def test_subtitle_does_not_split_a_partially_qualified_heading():
    assert yama_word_obsidian._split_subtitle_entries("간종양 (김경희 교수님) · 부록") == [["간종양 (김경희 교수님) · 부록", ""]]
    assert yama_word_obsidian._split_subtitle_entries("종양이해의 기초 (1)·(2) (강동욱 교수님) · 간종양 (김경희 교수님)") == [["종양이해의 기초 (1)·(2)", "강동욱"], ["간종양", "김경희"]]
    assert yama_word_obsidian._split_subtitle_entries("간종양 · 담도 (김경희 교수님)") == [["간종양 · 담도", "김경희"]]
    assert yama_word_obsidian._split_subtitle_entries("간종양 (김경희 교수님) · 부록 · 감염 (강동욱 교수님)") == [["간종양 (김경희 교수님) · 부록 · 감염 (강동욱 교수님)", ""]]


def test_to_word_cli_reports_missing_image_and_returns_nonzero(tmp_path, capsys, unavailable_word_layout):
    md = tmp_path / "bank.md"
    md.write_text("> [!question] [객관식] 25년 3번\n> 사진은?\n> ![[missing_unique_yama.png]]\n> ① 첫째\n> ② 둘째\n", encoding="utf-8")
    code = yama_word_obsidian.main(["to-word", "--md", str(md), "--out", str(tmp_path / "out.docx")])
    report = json.loads(capsys.readouterr().out)
    assert code == 1
    assert report["verdict"] == "CHECK"
    assert report["missing_images"] == ["missing_unique_yama.png"]


def test_qc_detects_missing_original_question_numbers():
    ir = qc_ir()
    ir["sections"][0]["questions"][0]["source_history"] = "25년 88번 · 23년 76번"
    answers = qc_answers()
    markdown = yama_word_obsidian.render_markdown(ir, answers)
    assert "25년 88번 · 23년 76번" in markdown
    assert yama_word_obsidian.run_qc(ir, answers, markdown, "year-desc")["verdict"] == "OK"
    changed = markdown.replace("25년 88번 · 23년 76번", "25년 · 23년", 1)
    report = yama_word_obsidian.run_qc(ir, answers, changed, "year-desc")
    assert any(issue["code"] == "question_metadata" and "source_history" in issue["detail"] for issue in report["issues"])


def test_to_word_reverse_qc_detects_saved_text_loss(tmp_path, monkeypatch):
    class DamagingLayout:
        def __init__(self, document, **kwargs):
            self.document = document

        def add_block(self, start, key):
            pass

        def save(self, path):
            self.document.paragraphs[-1].text = "손실된 문장"
            self.document.save(path)
            return {"verdict": "CHECK", "issues": ["Word COM unavailable"]}

    monkeypatch.setattr(yama_word_obsidian, "_new_layout", DamagingLayout)
    markdown = "> [!question] [객관식] 25년 3번\n> **어느 것인가?**\n> ① 첫째\n> ② 둘째\n"
    report = yama_word_obsidian.build_word_from_markdown(markdown, tmp_path / "bank.md", tmp_path / "out.docx", "문항집")
    assert report["text_integrity"]["match"] is False
    assert report["verdict"] == "CHECK"


def test_parse_docx_does_not_silently_drop_an_image_inside_shared_stem(tmp_path):
    out = tmp_path / "shared.docx"
    write_shared_stem_docx(out)
    image = tmp_path / "pixel.png"
    image.write_bytes(PNG_1X1)
    document = Document(out)
    document.tables[0].cell(0, 0).add_paragraph().add_run().add_picture(str(image))
    document.save(out)
    with pytest.raises(yama_word_obsidian.SkillInputError) as failure:
        yama_word_obsidian.parse_docx(out, tmp_path / "work")
    assert failure.value.code == "shared_stem_image"


def test_word_strip_markdown_keeps_literal_multiplication():
    assert yama_word_obsidian._strip_word_markdown("a * b * c") == "a * b * c"
    assert yama_word_obsidian._strip_word_markdown("**25·23년선지**") == "25·23년선지"
    assert yama_word_obsidian._strip_word_markdown("*📝 병합 공시: 그대로.*") == "📝 병합 공시: 그대로."


def test_shared_stem_binding_survives_an_intervening_image_table(tmp_path):
    out = tmp_path / "shared.docx"
    write_shared_stem_docx(out)
    image = tmp_path / "pixel.png"
    image.write_bytes(PNG_1X1)
    document = Document(out)
    second = next(p for p in document.paragraphs if p.text.startswith("[24]"))
    second._p.addprevious(document.tables[0]._tbl)
    table = document.add_table(rows=1, cols=1)
    table.cell(0, 0).paragraphs[0].add_run().add_picture(str(image))
    second._p.addprevious(table._tbl)
    document.save(out)
    ir = yama_word_obsidian.parse_docx(out, tmp_path / "work")
    first, second = ir["sections"][0]["questions"]
    assert first["body"][-1]["kind"] == "image"
    assert "shared_stem" not in first
    assert second["shared_stem"]["label"] == SHARED_STEM_LABEL_TEXT


def test_source_history_preserves_mixed_known_unknown_and_alternate_school_years():
    history = "25년 1번 · 연도미상 ?번 · 건양대23년 2번"
    ir = qc_ir()
    question = ir["sections"][0]["questions"][0]
    question["source_history"] = history
    question["years"] = [25, 0, -977]
    markdown = yama_word_obsidian.render_markdown(ir, qc_answers())
    parsed = yama_word_obsidian.parse_markdown_questions(markdown)
    assert parsed[0]["years"] == [25, 0, -977]
    assert yama_word_obsidian._word_questions_from_markdown(markdown)[0]["years"] == ["25", "연도미상", "건양대23"]
    assert yama_word_obsidian.run_qc(ir, qc_answers(), markdown, "year-desc")["verdict"] == "OK"


@pytest.mark.parametrize("image_exists", [False, True])
def test_to_word_rejects_shared_stem_images_before_any_output(tmp_path, image_exists, unavailable_word_layout):
    if image_exists:
        (tmp_path / "figure.png").write_bytes(PNG_1X1)
    markdown = "> [!question] [객관식] 25년 1번\n> > [!quote] 공통지문\n> > ![[figure.png]]\n>\n> 무엇인가?\n> ① 첫째\n> ② 둘째\n"
    out = tmp_path / "out.docx"
    with pytest.raises(yama_word_obsidian.SkillInputError) as failure:
        yama_word_obsidian.build_word_from_markdown(markdown, tmp_path / "bank.md", out, "문항집")
    assert failure.value.code == "shared_stem_image"
    assert not out.exists()


def test_source_history_with_two_questions_in_one_year_does_not_duplicate_year_metadata():
    ir = qc_ir()
    question = ir["sections"][0]["questions"][0]
    question["source_history"] = "25년 1번 · 25년 3번 · 23년 4번"
    markdown = yama_word_obsidian.render_markdown(ir, qc_answers())
    assert yama_word_obsidian.parse_markdown_questions(markdown)[0]["years"] == [25, 23]
    assert yama_word_obsidian.run_qc(ir, qc_answers(), markdown, "year-desc")["verdict"] == "OK"


STATEMENT_STEM = (
    "미코플라스마과에 속한 세균의 특성으로 옳은 것을 모두 고르시오."
    " 가) 페니실린에 내성을 가지고 있다."
    " 나) 그람염색이 되지 않는다."
    " 다) 0.45 μm 여과기를 통과한다."
)


def statement_ir():
    """An older Word file keeps its 가) … statements inside the stem paragraph."""
    ir = qc_ir()
    ir["sections"][0]["questions"][0]["stem"] = STATEMENT_STEM
    return ir


def test_split_stem_statements_separates_a_sequential_korean_list():
    """Statements buried in the stem are the 보기 a reader must scan item by item."""
    head, statements = yama_word_obsidian.split_stem_statements(STATEMENT_STEM)

    assert head == "미코플라스마과에 속한 세균의 특성으로 옳은 것을 모두 고르시오."
    assert statements == [
        "가) 페니실린에 내성을 가지고 있다.",
        "나) 그람염색이 되지 않는다.",
        "다) 0.45 μm 여과기를 통과한다.",
    ]
    assert " ".join([head, *statements]) == STATEMENT_STEM


@pytest.mark.parametrize(
    "stem",
    [
        "피부 소독에 적합한 것은?",
        "가. 문두 없이 시작한다 나. 둘째 항목",
        "옳은 것은? 가) 하나 다) 셋 나) 둘",
        "옳은 것은? 가. 하나 다. 셋",
        "이 환자에서 가. 진단은?",
    ],
)
def test_split_stem_statements_keeps_an_unlisted_stem_whole(stem):
    """Splitting a stem that carries no ordered 가) … list would rewrite immutable text."""
    assert yama_word_obsidian.split_stem_statements(stem) == (stem, [])


def test_render_markdown_moves_stem_statements_into_a_nested_quote_box():
    """Statements left inline render as one unreadable wall of text."""
    markdown = yama_word_obsidian.render_markdown(statement_ir(), qc_answers())

    assert (
        "> 미코플라스마과에 속한 세균의 특성으로 옳은 것을 모두 고르시오.\n"
        ">\n"
        "> > [!quote] 보기\n"
        "> > 가) 페니실린에 내성을 가지고 있다.\n"
        "> > 나) 그람염색이 되지 않는다.\n"
        "> > 다) 0.45 μm 여과기를 통과한다.\n"
        ">\n"
        "> ① Chlorhexidine\n"
    ) in markdown
    assert yama_word_obsidian.lint_markdown(markdown) == []


def test_markdown_round_trip_restores_a_split_stem():
    """A split that cannot be rejoined would silently rewrite the immutable stem."""
    markdown = yama_word_obsidian.render_markdown(statement_ir(), qc_answers())

    parsed = yama_word_obsidian.parse_markdown_questions(markdown)

    assert parsed[0]["body_lines"][0] == STATEMENT_STEM


def test_qc_accepts_a_question_whose_stem_statements_were_split():
    """The display split must survive deterministic QC against the immutable source."""
    ir = statement_ir()
    markdown = yama_word_obsidian.render_markdown(ir, qc_answers())

    report = yama_word_obsidian.run_qc(ir, qc_answers(), markdown, "year-desc")

    assert report["verdict"] == "OK"
    assert report["issues"] == []


def test_lint_rejects_a_statement_box_that_has_no_stem_above_it():
    """A 보기 box in the shared-stem position has no stem to rejoin on reparse."""
    markdown = (
        "> [!question] [객관식] 25년 1번\n"
        "> > [!quote] 보기\n"
        "> > 가) 하나\n"
        "> > 나) 둘\n"
        ">\n"
        "> 무엇인가?\n"
        "> ① 첫째\n"
    )

    assert "statement_box_position" in issue_codes(
        yama_word_obsidian.lint_markdown(markdown)
    )


def test_to_word_round_trip_restores_a_split_stem_without_a_blank_paragraph():
    """The Word stem is one paragraph; a display-only split must not reach Word."""
    markdown = yama_word_obsidian.render_markdown(statement_ir(), qc_answers())

    parsed = yama_word_obsidian._word_questions_from_markdown(markdown)

    assert parsed[0]["body_lines"][0] == STATEMENT_STEM
    assert parsed[0]["body_lines"][1] == "① Chlorhexidine"


def test_qc_ignores_year_order_between_the_word_tag_and_the_source_history():
    """Word tags list years newest-first while '※ 출제 이력' ascends; the set is the question."""
    ir = qc_ir()
    question = ir["sections"][0]["questions"][0]
    question["years"] = [25, 23]
    question["source_history"] = "23년 4번 · 25년 1번"
    markdown = yama_word_obsidian.render_markdown(ir, qc_answers())

    report = yama_word_obsidian.run_qc(ir, qc_answers(), markdown, "year-desc")

    assert report["verdict"] == "OK"
    assert report["issues"] == []
