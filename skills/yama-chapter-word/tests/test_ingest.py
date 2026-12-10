"""Regression tests for ingest.py number labels and yama-pdf-md input compatibility."""
import collections
import csv
import importlib.util
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
DEMO = Path(__file__).resolve().parents[2] / "yama-pdf-md" / "examples" / "output"


def load_module(name):
    if str(SCRIPTS) not in sys.path:
        sys.path.insert(0, str(SCRIPTS))
    spec = importlib.util.spec_from_file_location(f"ycw_{name}", SCRIPTS / f"{name}.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


ingest = load_module("ingest")


@pytest.mark.parametrize("body, label, stem", [
    ("1. 45세 남자가 왔다.", "1.", "45세 남자가 왔다."),
    ("12. 다음 중 옳은 것은?", "12.", "다음 중 옳은 것은?"),
    ("106-1. 가장 가능성이 높은 진단은?", "106-1.", "가장 가능성이 높은 진단은?"),
    ("증례1. 58세 남자가 왔다.", "증례1.", "58세 남자가 왔다."),
    ("주관식 3 진단명을 쓰시오.", "주관식 3", "진단명을 쓰시오."),
    ("주관식 진단명을 쓰시오.", "주관식", "진단명을 쓰시오."),
    ("2번. 다음 중 옳은 것은?", "2번.", "다음 중 옳은 것은?"),
    # yama-pdf-md labels: shared stem range and unnumbered question.
    ("4~5. 다음 증례를 읽고 물음에 답하시오.", "4~5.", "다음 증례를 읽고 물음에 답하시오."),
    ("4\\~5. 다음 증례를 읽고 물음에 답하시오.", "4~5.", "다음 증례를 읽고 물음에 답하시오."),
    ("3-1~3-2. 다음 증례를 읽고 물음에 답하시오.", "3-1~3-2.", "다음 증례를 읽고 물음에 답하시오."),
    ("무번호. 다음 사진에서 보이는 소견은?", "무번호.", "다음 사진에서 보이는 소견은?"),
])
def test_number_label_forms(body, label, stem):
    assert ingest.split_stem(body) == (label, stem)


@pytest.mark.parametrize("body", [
    "45세 남자가 3일 전부터 왔다.",
    "1개월 전부터 가슴이 답답하다.",
    "2023년 시행된 검사 결과는?",
])
def test_stem_without_label_is_kept(body):
    assert ingest.split_stem(body) == ("", body)


@pytest.mark.skipif(not DEMO.is_dir(), reason="yama-pdf-md example output is not present")
def test_yama_pdf_md_demo_ingests_every_row():
    csv_path = DEMO / "DEMO_문항인덱스.csv"
    with csv_path.open(encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))
    ir = ingest.ingest(csv_path, sorted(DEMO.glob("*_rawmd.md")), DEMO / "동봉 이미지")
    assert [q["id"] for q in ir["questions"]] == [row["id"] for row in rows]
    by_id = {q["id"]: q for q in ir["questions"]}
    assert by_id["demo-s01-p0003-q02"]["number_label"] == "3-1."
    assert by_id["demo-s02-p0002-q01"]["number_label"] == "증례1."
    # Original answer lines are never printed.
    for q in ir["questions"]:
        for line in q["lines"]:
            if line["kind"] == "answer":
                assert line["print"] is False
    # MEQ sub-questions stay inside the parent block.
    subqs = [line for line in by_id["demo-s02-p0002-q01"]["lines"] if line["kind"] == "subq"]
    assert len(subqs) == 3
    # The exam meta line fixes 2023-2 as sitting (2); the plain 2023 sitting becomes (1).
    years = collections.Counter(q["year"] for q in ir["questions"] if q["year"].startswith("23"))
    assert years == {"23(1)": 5, "23(2)": 2}
    assert load_module("validate").year_label_conflicts(ir["questions"]) == []
    # A child of a shared_stem row finds its stem row; other questions do not.
    validate = load_module("validate")
    questions = ir["questions"]
    for child in ("demo-s01-p0003-q02", "demo-s01-p0003-q03"):
        assert validate.shared_stem_of(by_id[child], questions)["id"] == "demo-s01-p0003-q01"
    for other in ("demo-s01-p0002-q02", "demo-s01-p0003-q01", "demo-s01-p0005-q01"):
        assert validate.shared_stem_of(by_id[other], questions) is None


yama_ir = load_module("yama_ir")


def year_rows(*rows):
    return [{"id": f"q{i}", "order": i, "year_raw": year, "round_raw": rnd, "type": kind, "exam_date_raw": date}
            for i, (year, rnd, kind, date) in enumerate(rows)]


def test_two_sittings_of_one_exam_get_numbered_labels():
    questions = year_rows(("2031", "1차", "MCQ", "2031-03-04"), ("2031", "1차", "MCQ", ""),
                          ("2031-2", "1차", "MCQ", "2031-10-06"), ("2031년", "1차", "SAQ", "2031.10.06"),
                          ("2031", "2차", "MCQ", ""), ("2033", "1차", "MCQ", ""), ("연도미상", "", "MEQ", ""))
    review = yama_ir.assign_year_labels(questions)
    assert [q["year"] for q in questions] == ["31(1)", "31(1)", "31(2)", "31(2)", "31", "33", "연도미상"]
    assert review == []
    assert yama_ir.display_tag(questions[:6]) == "[33,31(2),31(1),31]"
    assert yama_ir.history_line([questions[2], questions[0]]) == "※ 출제 이력: 31(2)년 번호 미상 · 31(1)년 번호 미상"


def test_date_only_split_is_provisional_and_asks_the_user():
    questions = year_rows(("2030", "", "MEQ", "2030. 5. 20"), ("2030", "", "MEQ", "2030. 3. 2"),
                          ("2030", "1차", "MCQ", "2030.03.  ."), ("2030", "1차", "MCQ", "2030. 6. 3"),
                          ("2030", "2차", "MCQ", ""))
    review = yama_ir.assign_year_labels(questions)
    assert [q["year"] for q in questions] == ["30(2)", "30(1)", "30", "30", "30"]
    assert [entry["status"] for entry in review] == ["provisional"]
    assert review[0]["notes"][0].startswith("provisional: sittings split by exam date only")
    assert review[0]["options"] == ["하나의 시험으로 묶기", "시점별로 (1)(2) 나누기", "기타"]


def test_suffix_without_date_follows_suffix_order():
    questions = year_rows(("2032-2", "2차", "MCQ", ""), ("2032", "2차", "MCQ", "2032-04-01"),
                          ("2032", "2차", "MCQ", "2032-09-30"), ("2032-2", "2차", "MCQ", "2032-09-30"))
    yama_ir.assign_year_labels(questions)
    assert [q["year"] for q in questions] == ["32(2)", "32(1)", "32(2)", "32(2)"]


def test_exam_meta_fixes_the_label_before_automatic_rules():
    questions = year_rows(("2030", "", "MEQ", "2030. 5. 20"), ("2030", "", "MEQ", "2030. 3. 2"),
                          ("2030", "1차", "MCQ", ""), ("2030", "1차", "MCQ", ""))
    for q in questions[:2]:
        q["exam_meta"] = {"시행": "단일"}
    questions[3]["exam_meta"] = {"시행": "(2)"}
    review = yama_ir.assign_year_labels(questions)
    # A '(2)' row counts as a sitting of its exam, so the other sitting is '(1)', not plain.
    assert [q["year"] for q in questions] == ["30", "30", "30(1)", "30(2)"]
    assert review == []
    questions[0]["exam_meta"] = {"시행": "모름"}
    review = yama_ir.assign_year_labels(questions)
    assert any("not 단일 or (k)" in note for entry in review for note in entry["notes"])


@pytest.mark.parametrize("stem_no, stem, child_no, expected", [
    ("4~5", "다음 증례를 읽고 물음에 답하시오.", "4", True),
    ("4~5", "다음 증례를 읽고 물음에 답하시오.", "5", True),
    ("4~5", "다음 증례를 읽고 물음에 답하시오.", "6", False),
    ("3", "[3-1~3-2] 다음 증례를 읽고 물음에 답하시오.", "3-2", True),
    ("106", "다음 증례를 읽고 물음에 답하시오.", "106-1", True),
    ("106", "다음 증례를 읽고 물음에 답하시오.", "107", False),
    ("무번호", "다음 증례를 읽고 물음에 답하시오.", "7", False),
])
def test_shared_stem_covers(stem_no, stem, child_no, expected):
    validate = load_module("validate")
    assert validate.stem_covers({"source_no": stem_no, "stem": stem}, {"source_no": child_no}) is expected


exam_meta = load_module("exam_meta")
HEADER = "## 2030 가상과목 MEQ"


def meta_source(root, quote=True):
    """Two-sitting exam without round or suffix, in the yama-pdf-md header format."""
    root.mkdir(parents=True, exist_ok=True)
    lines = ["# 가상", "", HEADER, ""] + (["> 원문 표제: 가상과목 MEQ", "> 시험일: 2030. 3. 2", ""] if quote else [])
    rows = []
    for number, date in enumerate(("2030. 3. 2", "2030. 5. 20", "2030. 5. 20"), 1):
        qid = f"m-q{number}"
        lines += [f"**Q. {number}. 다음 증례의 진단은?** ^{qid}", "", f"증례 {number} 본문이다.", ""]
        rows.append({"id": qid, "source": "s01", "page": number, "pages": f"[{number}]", "source_no": str(number),
                     "type": "MEQ", "year_raw": "2030", "round_raw": "", "exam_date_raw": date,
                     "professor_raw": "", "status": "transcribed", "answer_status": "",
                     "markdown": f"[[raw#^{qid}]]"})
    raw = root / "raw.md"
    raw.write_text("\n".join(lines), encoding="utf-8")
    table = root / "questions.csv"
    with table.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)
    return raw, table


def test_exam_meta_line_changes_ingest_and_is_written_once(tmp_path):
    raw, table = meta_source(tmp_path / "vault")
    before_ir = ingest.ingest(table, [raw])
    assert [q["year"] for q in before_ir["questions"]] == ["30(1)", "30(2)", "30(2)"]
    assert [e["status"] for e in before_ir["year_review"]] == ["provisional"]
    original = raw.read_text(encoding="utf-8")
    backup = tmp_path / "backup"
    result = exam_meta.set_meta(raw, HEADER[3:], {"시행": "단일", "사유": "사용자 확인"}, backup,
                                csv_path=table, today="2030-12-01")
    assert result["status"] == "WRITTEN"
    text = raw.read_text(encoding="utf-8")
    assert text.count("> 시험메타:") == 1
    assert "> 시험일: 2030. 3. 2\n> 시험메타: 시행=단일; 확인일=2030-12-01; 사유=사용자 확인\n" in text
    assert exam_meta.fingerprint(text.split("\n")) == exam_meta.fingerprint(original.split("\n"))
    assert len(list(backup.glob("raw.md.*.bak"))) == 1
    after_ir = ingest.ingest(table, [raw])
    assert [q["year"] for q in after_ir["questions"]] == ["30", "30", "30"]
    assert after_ir["year_review"] == []
    assert [q["lines"] for q in after_ir["questions"]] == [q["lines"] for q in before_ir["questions"]]
    assert after_ir["exam_meta"][0]["meta"]["시행"] == "단일"
    again = exam_meta.set_meta(raw, HEADER[3:], {"시행": "단일"}, backup, today="2030-12-02")
    assert again["status"] == "UNCHANGED"
    assert raw.read_text(encoding="utf-8") == text


def test_exam_meta_refuses_conflicts_and_backup_inside_the_source_folder(tmp_path):
    raw, _ = meta_source(tmp_path / "vault", quote=False)
    with pytest.raises(SystemExit):
        exam_meta.set_meta(raw, HEADER[3:], {"시행": "단일"}, raw.parent / "bak")
    exam_meta.set_meta(raw, HEADER[3:], {"시행": "단일"}, tmp_path / "bak", today="2030-12-01")
    lines = raw.read_text(encoding="utf-8").split("\n")
    at = lines.index(HEADER)
    assert lines[at:at + 4] == [HEADER, "", "> 시험메타: 시행=단일; 확인일=2030-12-01", ""]
    with pytest.raises(SystemExit) as caught:
        exam_meta.set_meta(raw, HEADER[3:], {"시행": "2"}, tmp_path / "bak")
    assert caught.value.code == 2
    result = exam_meta.set_meta(raw, HEADER[3:], {"시행": "2"}, tmp_path / "bak", force=True, today="2030-12-03")
    assert result["meta"] == {"시행": "(2)", "확인일": "2030-12-03"}
    assert raw.read_text(encoding="utf-8").count("> 시험메타:") == 1


@pytest.mark.parametrize("raw, hidden", [
    ("원문 표시(파란색): 3)", True),
    ("원문 표시(파란색) 2번", True),
    ("원문 표시 — 문항 번호 40에 노란색 표시.", True),
    ("인쇄 답안 (p500) — 4", True),
    ("그림 표시: L", False),
    ("다음 표시된 부위의 명칭은?", False),
])
def test_source_answer_marks_are_never_printed(raw, hidden):
    line = ingest.classify(raw, "q1")
    assert (line["kind"] == "answer" and line["print"] is False) is hidden


@pytest.mark.parametrize("raw, kind, printed", [
    ("*[제작자 메모: 정답은 3번으로 보임]*", "memo", False),
    ("*[원본 표시: 2)에 동그라미]*", "memo", False),
    ("> *[제작자 메모: 판독 확인 필요]*", "memo", False),
    ("*[원문에 그림 미수록]*", "note", True),
])
def test_maker_memos_are_kept_but_not_printed(raw, kind, printed):
    line = ingest.classify(raw, "q1")
    assert (line["kind"], line.get("print", True)) == (kind, printed)


def test_year_labels_read_19xx_and_sort_by_century():
    assert yama_ir.year_label("1999") == "99"
    assert yama_ir.year_label("2015년도") == "15"
    questions = year_rows(("1999", "1차", "MCQ", ""), ("2023", "1차", "MCQ", ""))
    yama_ir.assign_year_labels(questions)
    assert yama_ir.display_tag(questions) == "[23,99]"


def test_year_label_conflicts_find_plain_next_to_numbered():
    validate = load_module("validate")
    rows = year_rows(("2023", "1차", "MCQ", ""), ("2023-2", "1차", "MCQ", ""), ("2023", "2차", "MCQ", ""))
    for q, label in zip(rows, ("23", "23(2)", "23")):
        q["year"] = label
    assert validate.year_label_conflicts(rows) == [{"exam": "23 1차 MCQ", "labels": ["23", "23(2)"]}]


def test_exam_meta_keeps_the_crlf_line_ending(tmp_path):
    raw, _ = meta_source(tmp_path / "vault")
    raw.write_bytes(raw.read_bytes().replace(b"\n", b"\r\n"))
    exam_meta.set_meta(raw, HEADER[3:], {"시행": "단일"}, tmp_path / "bak", today="2030-12-01")
    data = raw.read_bytes()
    assert data.count(b"\n") == data.count(b"\r\n")
    assert "> 시험메타: 시행=단일".encode("utf-8") in data
