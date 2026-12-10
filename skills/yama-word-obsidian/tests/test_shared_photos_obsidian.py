"""Source-preserving shared photographs and strict Word-authority regressions."""
import copy
import json
import importlib.util
from pathlib import Path

import pytest
from PIL import Image

from test_yama_word_obsidian import yama_word_obsidian as ywo, render_ir, valid_answer_document, bind_test_ir
from test_indications import bundle as annotation_bundle, ind


def approve_synthetic(manifest):
    """These tests use known solid-colour synthetic images, never medical review."""
    signed = {"reviewer": "synthetic-author", "independent_reviewer": "synthetic-reviewer",
              "rationale": "Known synthetic fixture", "independent_rationale": "Known fixture colours"}
    discovery = manifest["discovery_review"]
    discovery.update(signed)
    representatives, seen = [], set()
    for file in manifest["inventory"]["files"]:
        if file["sha256"] not in seen:
            representatives.append(file["id"])
            seen.add(file["sha256"])
    discovery["viewed_file_ids"] = representatives
    discovery["independent_viewed_file_ids"] = representatives
    for pair in manifest["pairs"]:
        pair.update(signed, verdict="different", independent_verdict="different")
    return manifest


@pytest.fixture
def photo_ir(tmp_path):
    work = tmp_path / "work"
    images = work / "동봉 이미지"
    images.mkdir(parents=True)
    Image.new("RGB", (80, 60), "pink").save(images / "shared.png")
    Image.new("RGB", (80, 60), "blue").save(images / "private.png")
    ir = render_ir()
    q1 = ir["sections"][0]["questions"][0]
    q1["years"] = [25]
    q1["body"].insert(0, {"kind": "image", "path": "동봉 이미지/shared.png"})
    q1["source_history"] = "25년 42번"
    q2 = copy.deepcopy(q1)
    q2.update(qid="q002", word_order=1, years=[22], source_history="22년 86번")
    q2["body"].append({"kind": "image", "path": "동봉 이미지/private.png"})
    ir["sections"][0]["questions"].append(q2)
    ir["meta"]["n_questions"] = 2
    generic = [{"id": q["qid"], "section": "section1", "images": [
        {"path": item["path"], "body_index": i} for i, item in enumerate(q["body"]) if item["kind"] == "image"],
        "payload": {"source_question": copy.deepcopy(q)}} for q in (q1, q2)]
    core = ywo._shared_photo_module()
    manifest = approve_synthetic(core.prepare_manifest(generic, "a" * 64, work))
    assert core.validate_manifest(manifest, image_root=work) == []
    ir["meta"]["shared_photos"] = {"manifest": manifest, "payload": {"questions": generic},
        "image_paths": {"동봉 이미지/shared.png": "동봉 이미지/shared.png", "동봉 이미지/private.png": "동봉 이미지/private.png"}}
    ir = bind_test_ir(ir, tmp_path / "source.docx", work)
    answers = valid_answer_document()
    second = copy.deepcopy(answers["answers"][0])
    second["qid"] = "q002"
    answers["answers"].append(second)
    return ir, answers, tmp_path / "out" / "bank.md"


def test_common_a_private_b_preserves_each_leaf_and_answers(photo_ir):
    ir, answers, _ = photo_ir
    before = copy.deepcopy((ir, answers))
    text = ywo.render_markdown(ir, answers, "word")
    assert text.count("[공통사진 문항]") == 1
    assert text.count("[!question] 소문항") == 2
    assert text.count("![[동봉 이미지/shared.png|400]]") == 1
    assert text.count("![[동봉 이미지/private.png|400]]") == 1
    assert text.index("private.png") > text.index("소문항 2")
    assert len(ywo.parse_markdown_questions(text, ir, "word")) == 2
    report = ywo.run_qc(ir, answers, text, "word")
    assert report["verdict"] == "OK", report["issues"]
    assert report["counts"]["images_ir"] == report["counts"]["images_md"] == 3
    assert report["shared_photos"]["displayed_images"] == 2
    assert (ir, answers) == before


@pytest.mark.parametrize("source_lines, boundary", [
    (["1) first choice", "5) HER2 mutation", "※ 앞 문항과 같은 공통 사진을 이용하는 소문항입니다."], 2),
    (["4) radiation therapy", "5)", "※ 원문 불완전 복기."], 2),
    (["1) Estrogen receptor antagonist", "2 - 5) ?", "※ 원문 불완전 복기. 제시 면역염색 사진은 복기되지 않음."], 1),
])
def test_native_list_regressions_separate_source_notes_from_choices(source_lines, boundary):
    # Native Obsidian QA found these three shapes absorbed into the last HTML li.
    question = {"body": [{"kind": "text", "text": line} for line in source_lines]}
    before = copy.deepcopy(question)
    actual = ywo.render_question_body(question)
    expected = ["> " + line for line in source_lines]
    expected.insert(boundary, ">")
    assert actual == expected
    assert question == before
    assert [line[2:] for line in actual if line != ">"] == source_lines


@pytest.mark.parametrize("grouped", [False, True])
def test_question_list_boundary_is_canonical_and_source_preserving(photo_ir, grouped):
    ir, answers, _ = photo_ir if grouped else (render_ir(), valid_answer_document(), None)
    q = ir["sections"][0]["questions"][0]
    q["body"].append({"kind": "text", "text": "※ 원문 불완전 복기."})
    before = copy.deepcopy((ir, answers))
    text = ywo.render_markdown(ir, answers, "word")
    boundary = "> >\n> > ※ 원문 불완전 복기." if grouped else ">\n> ※ 원문 불완전 복기."
    assert boundary in text
    assert ywo.run_qc(ir, answers, text, "word")["verdict"] == "OK"
    broken = text.replace(boundary, boundary.split("\n", 1)[1], 1)
    assert ywo.run_qc(ir, answers, broken, "word")["verdict"] == "CHECK"
    assert (ir, answers) == before


@pytest.mark.parametrize("mutation", [
    lambda text: text.replace("공통 사진 A 참조", "공통 사진 B 참조", 1),
    lambda text: text.replace("|400]]", "|350]]", 1),
    lambda text: text.replace("25년 42번", "25년 43번", 1),
    lambda text: text.replace("세포막", "세포벽", 1),
    lambda text: text.replace("> > [!question] 소문항 2", "> [!question] 소문항 2", 1),
])
def test_grouped_mutation_never_passes(photo_ir, mutation):
    ir, answers, _ = photo_ir
    rendered = ywo.render_markdown(ir, answers, "word")
    report = ywo.run_qc(ir, answers, mutation(rendered), "word")
    assert report["verdict"] == "CHECK"


def test_unreviewed_legacy_photos_cannot_emit(photo_ir):
    ir, answers, out = photo_ir
    del ir["meta"]["shared_photos"]
    with pytest.raises(ywo.SkillInputError, match="rebuild"):
        ywo.emit_markdown(ir, answers, out)
    assert not out.exists()


def test_changed_source_image_and_missing_review_fail(photo_ir):
    ir, answers, _ = photo_ir
    context = ir["meta"]["shared_photos"]
    context["manifest"]["discovery_review"]["independent_reviewer"] = ""
    with pytest.raises(ywo.SkillInputError, match="review"):
        ywo.render_markdown(ir, answers)


@pytest.mark.parametrize("failure", ["source_image", "missing_review", "missing_manifest"])
def test_qc_reports_review_failure_without_accepting_grouped_output(photo_ir, failure):
    ir, answers, _ = photo_ir
    text = ywo.render_markdown(ir, answers, "word")
    if failure == "source_image":
        Image.new("RGB", (80, 60), "green").save(Path(ir["meta"]["work_root"]) / "동봉 이미지/shared.png")
    elif failure == "missing_review":
        ir["meta"]["shared_photos"]["manifest"]["discovery_review"]["independent_reviewer"] = ""
    else:
        del ir["meta"]["shared_photos"]
    report = ywo.run_qc(ir, answers, text, "word")
    assert report["verdict"] == "CHECK"
    assert any(issue["code"] == "photo_review_required" for issue in report["issues"])


def test_year_filter_projects_fixed_group_to_singleton(photo_ir, monkeypatch):
    ir, answers, _ = photo_ir
    monkeypatch.setattr(ywo, "MIN_YEAR", 25)
    answers["answers"] = answers["answers"][:1]
    text = ywo.render_markdown(ir, answers)
    assert "[공통사진 문항]" not in text
    assert "![[동봉 이미지/shared.png|400]]" in text
    assert "[객관식] 25년 42번" in text
    assert ywo.run_qc(ir, answers, text, "year-desc")["verdict"] == "OK"


def test_emit_retains_durable_source_manifest_and_aliases(photo_ir):
    ir, answers, out = photo_ir
    ywo.emit_markdown(ir, answers, out, "word")
    bundle = json.loads(out.with_suffix(".shared-photos.json").read_text(encoding="utf-8"))
    assert bundle["ir"] == ir
    assert ywo._verify_shared_sidecar(out, ir, "word")["sha256"]
    for path in ir["meta"]["shared_photos"]["image_paths"].values():
        assert (out.parent / path).read_bytes() == (Path(ir["meta"]["work_root"]) / path).read_bytes()


def test_grouped_parser_requires_manifest(photo_ir):
    ir, answers, _ = photo_ir
    text = ywo.render_markdown(ir, answers)
    with pytest.raises(ywo.SkillInputError, match="manifest"):
        ywo.parse_markdown_questions(text)
    with pytest.raises(ywo.SkillInputError, match="manifest"):
        ywo._word_questions_from_markdown(text)


def test_section_boundary_keeps_identical_photos_separate(photo_ir):
    ir, answers, _ = photo_ir
    q2 = ir["sections"][0]["questions"].pop()
    ir["sections"].append({"kind": "main", "topic": "다른 절", "current": "", "questions": [q2]})
    stored = ir["meta"]["shared_photos"]
    generic = stored["payload"]["questions"]
    generic[1]["section"] = "section2"
    stored["manifest"] = approve_synthetic(ywo._shared_photo_module().prepare_manifest(generic, "a" * 64, ir["meta"]["work_root"]))
    text = ywo.render_markdown(ir, answers)
    assert "[공통사진 문항]" not in text
    assert text.count("shared.png|400") == 2


@pytest.fixture
def reviewed_annotation_bundle(annotation_bundle):
    ir, answers, path, annotation, out = annotation_bundle
    generic = [{"id": q["qid"], "section": "same-section", "images": [
        {"path": item["path"], "body_index": i} for i, item in enumerate(q["body"]) if item["kind"] == "image"],
        "payload": {"source_question": copy.deepcopy(q)}} for s in ir["sections"] for q in s["questions"]]
    manifest = approve_synthetic(ywo._shared_photo_module().prepare_manifest(generic, "b" * 64, path.parent))
    ir["meta"]["shared_photos"] = {"manifest": manifest, "payload": {"questions": generic},
                                  "image_paths": {"동봉 이미지/base_001.png": "동봉 이미지/base_001.png"}}
    ir = bind_test_ir(ir, Path(ir["meta"]["source_docx"]), path.parent)
    annotation["source"] = {key: ir["meta"][key] for key in ("source_docx_sha256", "ir_sha256")}
    path.write_text(json.dumps(annotation, ensure_ascii=False), encoding="utf-8")
    (path.parent / "questions.json").write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
    return ir, answers, path, annotation, out


def test_shared_annotation_once_preserves_each_explanation(reviewed_annotation_bundle):
    ir, answers, path, _, out = reviewed_annotation_bundle
    ywo.emit_markdown(ir, answers, out, "word", indications=path)
    text = out.read_text(encoding="utf-8")
    assert text.count("![[동봉 이미지/base_001.png|400]]") == 1
    assert text.count("![[동봉 이미지/indication_photo-1.png|400]]") == 1
    assert text.count("① 관찰 영역은 분홍색이며 원인 확정에는 추가 자료가 필요하다.") == 2
    assert text.count("사진 A Indication — 공통 표시 참조") == 2
    validated = ind.load_and_validate_indications(path, ir)
    report = ywo.run_qc(ir, answers, text, "word", indications=validated)
    assert report["verdict"] == "OK", report["issues"]


def test_indication_cannot_invent_a_second_word_group(reviewed_annotation_bundle):
    ir, answers, path, annotation, _ = reviewed_annotation_bundle
    # A separately validated bundle can still contradict Word's shared grouping.
    validated = ind.load_and_validate_indications(path, ir)
    duplicate = copy.deepcopy(validated["manifest"]["groups"][0])
    duplicate["group_id"] = "other-group"
    validated["manifest"]["groups"].append(duplicate)
    occurrence = copy.deepcopy(validated["manifest"]["deduplication"]["occurrences"][0])
    occurrence["group_id"] = "other-group"
    validated["manifest"]["deduplication"]["occurrences"].append(occurrence)
    with pytest.raises(ywo.SkillInputError, match="regroup"):
        ywo.render_markdown(ir, answers, indications=validated)


def test_cleanup_binds_and_retains_shared_sidecar(photo_ir):
    ir, answers, out = photo_ir
    work = Path(ir["meta"]["work_root"])
    qp, ap, rp = work / "questions.json", work / "answers.json", work / "qc.json"
    qp.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
    ap.write_text(json.dumps(answers, ensure_ascii=False), encoding="utf-8")
    ywo.emit_markdown(ir, answers, out, "word")
    report = ywo.run_qc(ir, answers, out.read_text(encoding="utf-8"), "word")
    ywo._augment_qc_report(report, ir, answers, qp, ap, out, rp)
    rp.write_text(json.dumps(report, ensure_ascii=False), encoding="utf-8")
    assert report["verdict"] == "OK", report["issues"]
    sidecar = out.with_suffix(".shared-photos.json")
    original = sidecar.read_bytes()
    sidecar.write_bytes(original + b" ")
    with pytest.raises(ywo.SkillInputError, match="manifest"):
        ywo._cleanup_work_dir(work, report, rp)
    assert qp.exists() and ap.exists()
    sidecar.write_bytes(original)
    ywo._cleanup_work_dir(work, report, rp)
    assert sidecar.read_bytes() == original
    assert (out.parent / "동봉 이미지/shared.png").is_file()
    assert not qp.exists()


def test_embedded_review_still_requires_measured_word_qc(photo_ir, tmp_path):
    from docx import Document
    ir, _, _ = photo_ir
    source = tmp_path / "unmeasured.docx"
    Document().save(source)
    shared = ir["meta"]["shared_photos"]
    ywo._shared_photo_module().embed_docx_manifest(source, shared["manifest"], shared["payload"],
                                                  image_root=ir["meta"]["work_root"])
    with pytest.raises(ywo.SkillInputError, match="pagination"):
        ywo.parse_docx(source, tmp_path / "parsed")


@pytest.fixture
def built_reviewed_word(tmp_path, monkeypatch):
    """Build synthetic sources with only pagination mocked, never review/provenance gates."""
    root = Path(__file__).resolve().parents[3]
    spec = importlib.util.spec_from_file_location("shared_word_test_fixture", root / "tests/test_shared_photo_word.py")
    fixture = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(fixture)
    raw = fixture.fixture(tmp_path, partial=True)
    raw.write_text("#### 사진 — 교수\n"
        "**Q. 1. 피부 소독에 적합한 것은?** [22본1_2차]\n![[a.png]]\n![[b1.png]]\n① Chlorhexidine\n② Ethylene oxide\n"
        "**Q. 2. 피부 소독에 적합한 것은?** [25본1_2차]\n![[a.png]]\n![[b2.png]]\n① Chlorhexidine\n② Ethylene oxide\n"
        "**Q. 3. 피부 소독에 적합한 것은?** [24본1_2차]\n① Chlorhexidine\n② Ethylene oxide\n", encoding="utf-8")
    args = fixture.make_args(tmp_path, raw)
    args.photo_review = str(fixture.reviewed(fixture.BUILDERS[0], tmp_path, raw))
    monkeypatch.setattr(fixture.yama_layout, "measure_word", fixture.measured)
    report = fixture.BUILDERS[0].build(args)
    assert report["verdict"] == "OK", report
    source = tmp_path / "fixture.docx"
    return source, fixture.core.read_docx_manifest(source), tmp_path


def answers_for_source(ir):
    answers = valid_answer_document()
    base = answers["answers"][0]
    answers["answers"] = []
    for section in ir["sections"]:
        for q in section["questions"]:
            answer = copy.deepcopy(base)
            answer["qid"] = q["qid"]
            answers["answers"].append(answer)
    return answers


def test_parser_word_sort_follows_actual_xml_not_historical_source_order(built_reviewed_word):
    source, envelope, root = built_reviewed_word
    ir = ywo.parse_docx(source, root / "parsed")
    actual = [q["qid"] for s in ir["sections"] for q in ywo.ordered_questions(s, "word")]
    assert actual == [q["id"] for q in envelope["payload"]["word_questions"]]
    assert actual[0].endswith("00002") and actual[1].endswith("00001")
    answers = answers_for_source(ir)
    text = ywo.render_markdown(ir, answers, "word")
    assert text.index("25년") < text.index("22년")
    assert "## " + envelope["payload"]["word_questions"][0]["source_section_heading"] in text
    assert ywo.run_qc(ir, answers, text, "word")["verdict"] == "OK"


def test_parser_rejects_payload_section_drift(built_reviewed_word):
    source, envelope, root = built_reviewed_word
    changed = copy.deepcopy(envelope["payload"])
    changed["word_questions"][0]["source_section"] = "changed section"
    ywo._shared_photo_module().embed_docx_manifest(source, envelope["manifest"], changed, image_root=root)
    with pytest.raises(ywo.SkillInputError, match="section|reconstruction"):
        ywo.parse_docx(source, root / "parsed")


def test_professor_boundary_preserves_full_visible_heading(built_reviewed_word, monkeypatch):
    _, _, tmp_path = built_reviewed_word
    root = Path(__file__).resolve().parents[3]
    spec = importlib.util.spec_from_file_location("shared_word_split_fixture", root / "tests/test_shared_photo_word.py")
    fixture = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(fixture)
    raw = tmp_path / "raw.md"
    args = fixture.make_args(tmp_path, raw)
    year_prof = {"default": {"22": "Other professor", "25": "교수", "24": "교수"}}
    mapping = tmp_path / "year-prof.json"
    mapping.write_text(json.dumps(year_prof, ensure_ascii=False), encoding="utf-8")
    args.year_prof = str(mapping)
    args.photo_review = str(fixture.reviewed(fixture.BUILDERS[0], tmp_path, raw, year_prof=year_prof))
    monkeypatch.setattr(fixture.yama_layout, "measure_word", fixture.measured)
    assert fixture.BUILDERS[0].build(args)["verdict"] == "OK"
    ir = ywo.parse_docx(tmp_path / "fixture.docx", tmp_path / "split-parsed")
    answers = answers_for_source(ir)
    text = ywo.render_markdown(ir, answers, "word")
    assert len(ir["sections"]) == 2
    assert "Other professor" in text
    assert "[공통사진 문항]" not in text
    for section in ir["sections"]:
        assert "## " + section["source_heading"] in text
    assert ywo.run_qc(ir, answers, text, "word")["verdict"] == "OK"


def test_reviewed_word_emit_qc_cleanup_and_reverse_share_one_plan(built_reviewed_word):
    source, envelope, root = built_reviewed_word
    work = root / "work"
    ir = ywo.parse_docx(source, work)
    answers = answers_for_source(ir)
    ywo.verify_ir_provenance(ir)
    assert ywo.validate_answers(ir, answers) == []
    out = root / "out" / "bank.md"
    ywo.emit_markdown(ir, answers, out, "word")
    ap, qp, rp = work / "answers.json", work / "questions.json", work / "qc.json"
    ap.write_text(json.dumps(answers, ensure_ascii=False), encoding="utf-8")
    report = ywo.run_qc(ir, answers, out.read_text(encoding="utf-8"), "word")
    ywo._augment_qc_report(report, ir, answers, qp, ap, out, rp)
    rp.write_text(json.dumps(report, ensure_ascii=False), encoding="utf-8")
    assert report["verdict"] == "OK", report["issues"]
    ywo._cleanup_work_dir(work, report, rp)
    reverse = ywo.build_word_from_markdown(out.read_text(encoding="utf-8"), out, root / "reverse.docx", "역변환")
    assert reverse["verdict"] == "OK", reverse
    restored = ywo.parse_docx(root / "reverse.docx", root / "restored")
    original = [q for s in ir["sections"] for q in s["questions"]]
    reparsed = [q for s in restored["sections"] for q in s["questions"]]
    assert [q["qid"] for q in original] == [q["qid"] for q in reparsed]
    assert [(q["stem"], q["source_history"], q["years"]) for q in original] == [
        (q["stem"], q["source_history"], q["years"]) for q in reparsed]
