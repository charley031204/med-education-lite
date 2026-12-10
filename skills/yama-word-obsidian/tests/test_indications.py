"""Durable annotation bindings and canonical output regressions."""
import copy
import importlib.util
import json
import os
import shutil
from pathlib import Path

import pytest
from PIL import Image

from test_yama_word_obsidian import bind_test_ir, qc_ir, qc_answers, yama_word_obsidian as ywo

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"


@pytest.fixture(autouse=True)
def isolated_annotation_prerequisite(monkeypatch):
    """Test annotation provenance independently; shared Word gates have their own suite."""
    monkeypatch.setattr(ywo, "_require_photo_review", lambda ir: None)


def load_module(name):
    spec = importlib.util.spec_from_file_location(name, SCRIPTS / f"{name}.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


ind = load_module("indications")
renderer = load_module("render_indication")


def save(path, obj):
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


@pytest.fixture
def bundle(tmp_path):
    work = tmp_path / "work"
    work.mkdir()
    images = work / "동봉 이미지"
    images.mkdir()
    source = images / "base_001.png"
    Image.new("RGB", (600, 400), (210, 160, 170)).save(source)
    ir = qc_ir()
    ir["sections"][0]["questions"][1]["body"].append({"kind": "image", "path": "동봉 이미지/base_001.png"})
    ir = bind_test_ir(ir, tmp_path / "source.docx", work)
    questions = ir["sections"][0]["questions"]
    group_path = work / "group.json"
    group = {
        "group_id": "photo-1", "source_path": "동봉 이미지/base_001.png",
        "annotations": [{"id": 1, "start": [100, 100], "end": [250, 180], "feature": "관찰 영역", "visible_basis": "분홍색 영역", "limitation": "진단은 확정할 수 없음"}],
        "output_image": "동봉 이미지/indication_photo-1.png",
        "overlay_mask": "bank-review/photo-1-overlay.png",
        "preview_350": "bank-review/photo-1-preview.png",
    }
    save(group_path, group)
    renderer.render(group_path)
    rendered = json.loads(group_path.read_text(encoding="utf-8"))
    group = {
        "group_id": "photo-1", "canonical_occurrence_id": "q001-image1", "target_qids": ["q001", "q002"],
        "source_image": "동봉 이미지/base_001.png", "source_sha256": ind.sha256_file(source), "source_dimensions": [600, 400],
        "annotations": group["annotations"], "annotation_count_justification": "",
        "questions": [{"qid": q["qid"], "question_original": ind.question_snapshot(q), "question_sha256": ind.question_sha256(q), "explanation_lines": ["① 관찰 영역은 분홍색이며 원인 확정에는 추가 자료가 필요하다."], "limitation": "진단 불확실"} for q in questions],
        "source_evidence": [{"source": "lecture.md", "location": "p.1", "text": "형태를 관찰한다."}],
        "output_image": "동봉 이미지/indication_photo-1.png", "output_sha256": ind.sha256_file(Path(rendered["output_image"])),
        "review_assets": {"overlay": "bank-review/photo-1-overlay.png", "overlay_sha256": ind.sha256_file(Path(rendered["overlay_mask"])), "preview_350": "bank-review/photo-1-preview.png", "preview_sha256": ind.sha256_file(Path(rendered["preview_350"]))},
        "renderer": rendered["renderer"],
        "author_review": {"author_id": "author", "source_seen": True, "full_seen": True, "preview_350_seen": True},
    }
    group["review"] = {"reviewer_id": "reviewer", "author_id": "author", "verdict": "PASS", "payload_sha256": ind.group_payload_sha256(group), "source_sha256": group["source_sha256"], "output_sha256": group["output_sha256"], "source_seen": True, "full_seen": True, "preview_350_seen": True, "endpoints_checked": True, "observation_inference_checked": True, "issues": []}
    manifest = {
        "schema": "yama-indication/1.0", "status": "APPROVED_FOR_INTEGRATION", "annotation_method": "python-pixel-overlay",
        "scope": {"selected_qids": ["q001", "q002"], "selection_reason": "selected photographs", "min_year": None},
        "source": {key: ir["meta"][key] for key in ("source_docx_sha256", "ir_sha256")},
        "deduplication": {"reviewed_before_annotation": True, "method": "direct visual comparison", "occurrences": [{"occurrence_id": q["qid"] + "-image1", "qid": q["qid"], "source_image": "동봉 이미지/base_001.png", "source_sha256": group["source_sha256"], "group_id": "photo-1", "relation": "same", "visual_basis": "visually identical", "in_scope": True} for q in questions]},
        "groups": [group], "integrated_review": {"verdict": "PASS", "groups": ["photo-1"], "issues": []},
    }
    path = work / "indications.json"
    save(path, manifest)
    answers = qc_answers()
    save(work / "questions.json", ir)
    save(work / "answers.json", answers)
    return ir, answers, path, manifest, tmp_path / "final" / "bank.md"


def test_canonical_emit_shared_photo_preserves_questions_and_durable_bundle(bundle):
    ir, answers, path, manifest, out = bundle
    validated = ind.load_and_validate_indications(path, ir)
    ywo.emit_markdown(ir, answers, out, indications=path)
    text = out.read_text(encoding="utf-8")
    assert text.count("[!example] 사진 Indication") == 2
    assert text.count("![[동봉 이미지/indication_photo-1.png|400]]") == 2
    assert ywo.parse_markdown_questions(text) == ywo.parse_markdown_questions(ywo.render_markdown(ir, answers))
    assert ywo.run_qc(ir, answers, text, "year-desc", indications=validated)["verdict"] == "OK"
    assert (out.parent / "bank.indications.json").read_bytes() == path.read_bytes()
    assert (out.parent / manifest["groups"][0]["review_assets"]["overlay"]).is_file()


@pytest.mark.parametrize("change", ["coordinates", "explanation", "question", "self_review", "unseen", "issues", "scope", "coverage", "number", "source_digest", "traversal"])
def test_bad_manifest_rejected_before_existing_output_changes(bundle, change):
    ir, answers, path, manifest, out = bundle
    group = manifest["groups"][0]
    if change == "coordinates": group["annotations"][0]["end"] = [251, 180]
    elif change == "explanation": group["questions"][0]["explanation_lines"] = ["① changed"]
    elif change == "question": group["questions"][0]["question_original"]["stem"] = "changed"
    elif change == "self_review": group["review"]["reviewer_id"] = "author"
    elif change == "unseen": group["review"]["preview_350_seen"] = False
    elif change == "issues": group["review"]["issues"] = ["unresolved"]
    elif change == "scope": manifest["scope"]["selected_qids"] = ["q001"]
    elif change == "coverage": manifest["deduplication"]["occurrences"].pop()
    elif change == "number": group["questions"][0]["explanation_lines"] = ["② missing mark"]
    elif change == "source_digest": group["source_sha256"] = "0" * 64
    elif change == "traversal": group["output_image"] = "../escape.png"
    save(path, manifest)
    out.parent.mkdir()
    out.write_text("prior bank", encoding="utf-8")
    with pytest.raises(ywo.SkillInputError):
        ywo.emit_markdown(ir, answers, out, indications=path)
    assert out.read_text(encoding="utf-8") == "prior bank"
    assert not (out.parent / "동봉 이미지").exists()


def test_reemit_without_manifest_cannot_silently_drop_indications(bundle):
    ir, answers, path, _, out = bundle
    ywo.emit_markdown(ir, answers, out, indications=path)
    before = out.read_bytes()
    with pytest.raises(ywo.SkillInputError, match="[Ii]ndication"):
        ywo.emit_markdown(ir, answers, out)
    assert out.read_bytes() == before


def test_derived_asset_collision_never_overwrites_unrelated_file(bundle):
    ir, answers, path, manifest, out = bundle
    conflict = out.parent / manifest["groups"][0]["output_image"]
    conflict.parent.mkdir(parents=True)
    conflict.write_bytes(b"unrelated image")
    with pytest.raises(ywo.SkillInputError, match="[Cc]ollision"):
        ywo.emit_markdown(ir, answers, out, indications=path)
    assert conflict.read_bytes() == b"unrelated image"
    assert not out.exists()


def test_cli_qc_and_cleanup_bind_durable_assets_and_refuse_stale_changes(bundle, capsys):
    ir, answers, path, manifest, out = bundle
    work = path.parent
    ywo.emit_markdown(ir, answers, out, indications=path)
    report_path = work / "qc_report.json"
    args = ["qc", "--questions", str(work / "questions.json"), "--answers", str(work / "answers.json"), "--md", str(out), "--indications", str(path), "--report", str(report_path)]
    assert ywo.main(args) == 0
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["annotations"]["manifest_path"] == str((out.parent / "bank.indications.json").resolve())
    assert report["annotations"]["counts"] == {"occurrences": 2, "unique_images": 1}
    assert report["counts"]["images_ir"] == report["counts"]["images_md"] == 2
    asset = out.parent / manifest["groups"][0]["review_assets"]["preview_350"]
    original = asset.read_bytes()
    asset.write_bytes(b"changed")
    with pytest.raises(ywo.SkillInputError): ywo._cleanup_work_dir(work, report, report_path)
    assert (work / "questions.json").exists()
    asset.write_bytes(original)
    ywo._cleanup_work_dir(work, report, report_path)
    assert out.exists() and asset.exists()
    assert (out.parent / "bank.indications.json").exists()
    assert not (work / "questions.json").exists()


def test_qc_checks_actual_final_annotation_bytes(bundle):
    ir, answers, path, manifest, out = bundle
    ywo.emit_markdown(ir, answers, out, indications=path)
    (out.parent / manifest["groups"][0]["output_image"]).write_bytes(b"stale")
    assert ywo.main(["qc", "--questions", str(path.parent / "questions.json"), "--answers", str(path.parent / "answers.json"), "--md", str(out), "--indications", str(path)]) == 1


def test_legacy_render_and_report_have_no_annotation_state(bundle):
    ir, answers, _, _, _ = bundle
    legacy = ywo.render_markdown(ir, answers)
    assert legacy == ywo.render_markdown(ir, answers, indications=None)
    assert "annotations" not in ywo.run_qc(ir, answers, legacy, "year-desc")


def test_real_korean_bracketed_source_attachment_and_bank_names(bundle):
    ir, answers, path, manifest, out = bundle
    old = "동봉 이미지/base_001.png"
    new = "동봉 이미지/[2차]유방_base_001.png"
    (path.parent / old).rename(path.parent / new)
    source = Path(ir["meta"]["source_docx"])
    source.rename(source.with_name("[2차]유방 문항.docx"))
    for question in ir["sections"][0]["questions"]:
        for item in question["body"]:
            if item.get("path") == old:
                item["path"] = new
    ir = bind_test_ir(ir, source.with_name("[2차]유방 문항.docx"), path.parent)
    manifest["source"] = {key: ir["meta"][key] for key in ("source_docx_sha256", "ir_sha256")}
    for occurrence in manifest["deduplication"]["occurrences"]:
        occurrence["source_image"] = new
    group = manifest["groups"][0]
    group["source_image"] = new
    for record, question in zip(group["questions"], ir["sections"][0]["questions"]):
        record["question_original"] = ind.question_snapshot(question)
        record["question_sha256"] = ind.question_sha256(question)
    group["review"]["payload_sha256"] = ind.group_payload_sha256(group)
    path = path.with_name("[2차]유방.indications.json")
    save(path, manifest)
    out = out.with_name("[2차]유방 문항집.md")
    ywo.emit_markdown(ir, answers, out, indications=path)
    assert (out.parent / new).is_file()
    assert out.with_suffix(".indications.json").is_file()


@pytest.mark.parametrize("field", ["output_image", "overlay", "preview_350", "source_image"])
def test_actual_asset_changes_fail_before_emission(bundle, field):
    ir, answers, path, manifest, out = bundle
    group = manifest["groups"][0]
    relative = group[field] if field in group else group["review_assets"][field]
    (path.parent / relative).write_bytes(b"mutated")
    with pytest.raises(ywo.SkillInputError):
        ywo.emit_markdown(ir, answers, out, indications=path)
    assert not out.exists()


def test_same_question_can_show_multiple_distinct_groups(bundle):
    ir, answers, path, manifest, out = bundle
    group = copy.deepcopy(manifest["groups"][0])
    group["group_id"] = "photo-2"
    group["canonical_occurrence_id"] = "q001-image2"
    group["target_qids"] = ["q001"]
    group["questions"] = group["questions"][:1]
    for field in ("output_image",):
        original = group[field]
        group[field] = original.replace("photo-1", "photo-2")
        (path.parent / group[field]).write_bytes((path.parent / original).read_bytes())
    for field in ("overlay", "preview_350"):
        original = group["review_assets"][field]
        group["review_assets"][field] = original.replace("photo-1", "photo-2")
        (path.parent / group["review_assets"][field]).write_bytes((path.parent / original).read_bytes())
    question = ir["sections"][0]["questions"][0]
    question["body"].append({"kind": "image", "path": group["source_image"]})
    ir = bind_test_ir(ir, Path(ir["meta"]["source_docx"]), path.parent)
    for record in (group["questions"][0], manifest["groups"][0]["questions"][0]):
        record["question_original"] = ind.question_snapshot(question)
        record["question_sha256"] = ind.question_sha256(question)
    manifest["source"] = {key: ir["meta"][key] for key in ("source_docx_sha256", "ir_sha256")}
    occurrence = copy.deepcopy(manifest["deduplication"]["occurrences"][0])
    occurrence.update(occurrence_id="q001-image2", group_id="photo-2", relation="distinct")
    manifest["deduplication"]["occurrences"].append(occurrence)
    manifest["groups"].append(group)
    manifest["integrated_review"]["groups"].append("photo-2")
    for record in manifest["groups"]:
        record["review"]["payload_sha256"] = ind.group_payload_sha256(record)
    save(path, manifest)
    ywo.emit_markdown(ir, answers, out, indications=path)
    markdown = out.read_text(encoding="utf-8")
    assert markdown.count("[!example] 사진 Indication") == 3
    assert len(ywo._word_questions_from_markdown(markdown)) == 2
    assert "indication_" not in str(ywo._word_questions_from_markdown(markdown))


def test_min_year_mismatch_and_filtered_target_fail(bundle, monkeypatch):
    ir, answers, path, manifest, out = bundle
    monkeypatch.setattr(ywo, "MIN_YEAR", 25)
    answers["answers"] = answers["answers"][:1]
    with pytest.raises(ywo.SkillInputError, match="min_year"):
        ywo.emit_markdown(ir, answers, out, indications=path)
    manifest["scope"]["min_year"] = 25
    save(path, manifest)
    with pytest.raises(ywo.SkillInputError, match="filtered"):
        ywo.emit_markdown(ir, answers, out, indications=path)


def test_qc_detects_moved_or_edited_indication_child(bundle):
    ir, answers, path, _, _ = bundle
    validated = ind.load_and_validate_indications(path, ir)
    markdown = ywo.render_markdown(ir, answers, indications=validated)
    for modified in (markdown.replace("사진 Indication", "사진", 1), markdown.replace("|400]]", "|350]]", 1)):
        assert ywo.run_qc(ir, answers, modified, "year-desc", indications=validated)["verdict"] == "CHECK"


def test_selected_question_mixed_image_scope_needs_explicit_exclusion_reason(bundle):
    ir, answers, path, manifest, out = bundle
    question = ir["sections"][0]["questions"][0]
    excluded_path = "동봉 이미지/diagram.png"
    Image.new("RGB", (100, 100), "white").save(path.parent / excluded_path)
    question["body"].append({"kind": "image", "path": excluded_path})
    ir = bind_test_ir(ir, Path(ir["meta"]["source_docx"]), path.parent)
    manifest["source"] = {key: ir["meta"][key] for key in ("source_docx_sha256", "ir_sha256")}
    group = manifest["groups"][0]
    group["questions"][0]["question_original"] = ind.question_snapshot(question)
    group["questions"][0]["question_sha256"] = ind.question_sha256(question)
    group["review"]["payload_sha256"] = ind.group_payload_sha256(group)
    occurrence = {"occurrence_id": "q001-diagram", "qid": "q001", "source_image": excluded_path,
                  "source_sha256": ind.sha256_file(path.parent / excluded_path), "group_id": None,
                  "relation": "distinct", "visual_basis": "schematic, not histology", "in_scope": False}
    manifest["deduplication"]["occurrences"].append(occurrence)
    save(path, manifest)
    with pytest.raises(ywo.SkillInputError):
        ywo.emit_markdown(ir, answers, out, indications=path)
    occurrence["exclusion_reason"] = "Nonhistology schematic outside requested photo scope"
    save(path, manifest)
    ywo.emit_markdown(ir, answers, out, indications=path)
    assert (out.parent / excluded_path).is_file()
    assert out.read_text(encoding="utf-8").count("[!example] 사진 Indication") == 2


def test_unrelated_existing_manifest_is_not_overwritten(bundle):
    ir, answers, path, _, out = bundle
    out.parent.mkdir()
    durable = out.with_suffix(".indications.json")
    durable.write_text('{"unrelated": true}', encoding="utf-8")
    with pytest.raises(ywo.SkillInputError, match="[Cc]ollision"):
        ywo.emit_markdown(ir, answers, out, indications=path)
    assert durable.read_text(encoding="utf-8") == '{"unrelated": true}'
    assert not out.exists()


def test_output_cannot_overwrite_source_docx(bundle):
    ir, answers, path, _, _ = bundle
    source = Path(ir["meta"]["source_docx"])
    before = source.read_bytes()
    with pytest.raises(ywo.SkillInputError, match="[Aa]lias|[Cc]ollision"):
        ywo.emit_markdown(ir, answers, source, indications=path)
    assert source.read_bytes() == before


def test_output_source_hardlink_alias_rejected(bundle):
    ir, answers, path, manifest, out = bundle
    group = manifest["groups"][0]
    original = path.parent / group["source_image"]
    target = path.parent / group["output_image"]
    target.unlink()
    os.link(original, target)
    group["output_sha256"] = ind.sha256_file(target)
    save(path, manifest)
    with pytest.raises(ywo.SkillInputError, match="alias"):
        ywo.emit_markdown(ir, answers, out, indications=path)
    assert not out.exists()


def test_renderer_claims_cannot_hide_nonpreserving_pixels(bundle):
    ir, answers, path, manifest, out = bundle
    group = manifest["groups"][0]
    output = path.parent / group["output_image"]
    with Image.open(output) as opened:
        changed = opened.copy()
    changed.putpixel((0, 0), (0, 0, 0))
    changed.save(output)
    group["output_sha256"] = ind.sha256_file(output)
    group["review"]["output_sha256"] = group["output_sha256"]
    group["review"]["payload_sha256"] = ind.group_payload_sha256(group)
    save(path, manifest)
    with pytest.raises(ywo.SkillInputError, match="reconstruct"):
        ywo.emit_markdown(ir, answers, out, indications=path)


def test_mutated_manifest_blocks_cleanup_before_any_delete(bundle):
    ir, answers, path, _, out = bundle
    ywo.emit_markdown(ir, answers, out, indications=path)
    report_path = path.parent / "qc_report.json"
    assert ywo.main(["qc", "--questions", str(path.parent / "questions.json"), "--answers", str(path.parent / "answers.json"),
                     "--md", str(out), "--indications", str(path), "--report", str(report_path)]) == 0
    report = json.loads(report_path.read_text(encoding="utf-8"))
    durable = out.with_suffix(".indications.json")
    durable.write_bytes(durable.read_bytes() + b"\n")
    with pytest.raises(ywo.SkillInputError, match="manifest changed"):
        ywo._cleanup_work_dir(path.parent, report, report_path)
    assert (path.parent / "questions.json").exists()
    assert (path.parent / "동봉 이미지/base_001.png").exists()


def select_only_first_photo(bundle):
    ir, answers, path, manifest, out = bundle
    other_path = "동봉 이미지/base_002.png"
    Image.new("RGB", (600, 400), "blue").save(path.parent / other_path)
    ir["sections"][0]["questions"][1]["body"][-1]["path"] = other_path
    ir = bind_test_ir(ir, Path(ir["meta"]["source_docx"]), path.parent)
    manifest["source"] = {key: ir["meta"][key] for key in ("source_docx_sha256", "ir_sha256")}
    manifest["scope"]["selected_qids"] = ["q001"]
    manifest["deduplication"]["occurrences"] = manifest["deduplication"]["occurrences"][:1]
    group = manifest["groups"][0]
    group["target_qids"] = ["q001"]
    group["questions"] = group["questions"][:1]
    group["review"]["payload_sha256"] = ind.group_payload_sha256(group)
    save(path.parent / "questions.json", ir)
    save(path, manifest)
    return ir, answers, path, manifest, out, other_path


def test_derived_asset_cannot_replace_unselected_question_original(bundle):
    ir, answers, path, manifest, out, other_path = select_only_first_photo(bundle)
    author_root = path.parent.parent / "author"
    shutil.copytree(path.parent, author_root)
    group = manifest["groups"][0]
    (author_root / other_path).write_bytes((author_root / group["output_image"]).read_bytes())
    group["output_image"] = other_path
    group["review"]["payload_sha256"] = ind.group_payload_sha256(group)
    author_manifest = author_root / path.name
    save(author_manifest, manifest)
    with pytest.raises(ywo.SkillInputError, match="[Cc]ollision|original"):
        ywo.emit_markdown(ir, answers, out, indications=author_manifest)
    assert not out.exists()


def test_annotated_qc_checks_unselected_final_original_bytes(bundle):
    ir, answers, path, _, out, other_path = select_only_first_photo(bundle)
    ywo.emit_markdown(ir, answers, out, indications=path)
    Image.new("RGB", (600, 400), "red").save(out.parent / other_path)
    assert ywo.main(["qc", "--questions", str(path.parent / "questions.json"), "--answers", str(path.parent / "answers.json"),
                     "--md", str(out), "--indications", str(path)]) == 1


@pytest.mark.parametrize("prefix", ["①②③", "1.", "1)"])
def test_photo_marker_prefix_allows_inline_question_choice_numbers(bundle, prefix):
    ir, answers, path, manifest, out = bundle
    group = manifest["groups"][0]
    group["annotations"].extend([
        {"id": 2, "start": [100, 230], "end": [260, 260], "feature": "두 번째 영역", "visible_basis": "분홍색 영역", "limitation": ""},
        {"id": 3, "start": [430, 100], "end": [450, 240], "feature": "세 번째 영역", "visible_basis": "분홍색 영역", "limitation": ""},
    ])
    author_path = path.parent / "group.json"
    author = json.loads(author_path.read_text(encoding="utf-8"))
    author["annotations"] = copy.deepcopy(group["annotations"])
    save(author_path, author)
    renderer.render(author_path)
    rendered = json.loads(author_path.read_text(encoding="utf-8"))
    group["renderer"] = rendered["renderer"]
    group["output_sha256"] = ind.sha256_file(path.parent / group["output_image"])
    group["review"]["output_sha256"] = group["output_sha256"]
    for field, digest_field in (("overlay", "overlay_sha256"), ("preview_350", "preview_sha256")):
        group["review_assets"][digest_field] = ind.sha256_file(path.parent / group["review_assets"][field])
    lines = group["questions"][0]["explanation_lines"]
    lines[:] = [f"{prefix} 관찰 소견은 선지 4) Phyllodes tumor와 연결되며 5) Mucinous carcinoma와 구별한다."]
    group["review"]["payload_sha256"] = ind.group_payload_sha256(group)
    save(path, manifest)
    ywo.emit_markdown(ir, answers, out, indications=path)
    assert lines[0] in out.read_text(encoding="utf-8")
    for invalid_prefix in ("④", "4.", "4)", "①④", "사진에서"):
        lines[:] = [f"{invalid_prefix} 관찰 소견은 선지 1)과 2) 판단에 사용한다."]
        group["review"]["payload_sha256"] = ind.group_payload_sha256(group)
        save(path, manifest)
        with pytest.raises(ywo.SkillInputError, match="missing annotation number"):
            ywo.emit_markdown(ir, answers, out, indications=path)
