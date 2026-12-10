"""Validate durable photo Indication bundles; never infer or grant visual approval."""

import argparse
import copy
import hashlib
import json
import math
import os
import re
import stat
from collections import Counter
from pathlib import Path, PureWindowsPath

from PIL import Image


class IndicationError(ValueError):
    pass


def require(condition, message):
    if not condition:
        raise IndicationError(message)


def canonical_sha256(value):
    return hashlib.sha256(json.dumps(value, ensure_ascii=False, sort_keys=True,
                                    separators=(",", ":"), allow_nan=False).encode("utf-8")).hexdigest()


def sha256_file(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def question_snapshot(question):
    """Bind every immutable question field, preserving body/list order."""
    return copy.deepcopy(question)


def question_sha256(question):
    return canonical_sha256(question_snapshot(question))


def group_payload_sha256(group):
    """Hash all group content except the two review records (no self-reference)."""
    return canonical_sha256({key: value for key, value in group.items()
                             if key not in ("review", "author_review")})


def safe_path(root, value):
    require(isinstance(value, str) and value.strip(), "Asset path must be text")
    windows = PureWindowsPath(value)
    relative = Path(value)
    require(not windows.drive and not windows.is_absolute() and not relative.is_absolute()
            and not any(part in ("..", ".") for part in windows.parts)
            and not any(c in value for c in ("\n", "\r", "|", "]]", ":", "\\")),
            f"Unsafe relative asset path: {value}")
    candidate = Path(os.path.abspath(Path(root) / relative))
    base = Path(os.path.abspath(root))
    require(candidate.is_relative_to(base) and candidate != base, f"Asset escapes bundle: {value}")
    for part in (candidate, *candidate.parents):
        if part.exists() or part.is_symlink():
            attrs = getattr(part.lstat(), "st_file_attributes", 0)
            require(not part.is_symlink() and not attrs & getattr(stat, "FILE_ATTRIBUTE_REPARSE_POINT", 0x400),
                    f"Reparse asset path: {part}")
    return candidate


def text(value, field, empty=False):
    require(isinstance(value, str) and (empty or value.strip()) and "\n" not in value and "\r" not in value,
            f"{field} must be {'single-line' if empty else 'nonempty single-line'} text")


def unique_strings(value, field, empty=False):
    require(isinstance(value, list) and (empty or value) and
            all(isinstance(item, str) and item for item in value) and len(set(value)) == len(value),
            f"{field} must contain unique names")
    return set(value)


def _check_rasters(group, paths):
    with Image.open(paths[group["source_image"]]) as opened:
        require(opened.mode in ("RGB", "RGBA", "L", "LA", "P", "1") and getattr(opened, "n_frames", 1) == 1,
                "Unsupported source raster")
        source_mode = opened.mode
        mode = "RGBA" if "A" in opened.getbands() or "transparency" in opened.info else "RGB"
        source = opened.convert(mode)
        profile = opened.info.get("icc_profile")
    with Image.open(paths[group["output_image"]]) as opened:
        require(opened.format == "PNG" and opened.mode == mode, "Output must preserve RGB/RGBA mode as PNG")
        require(opened.info.get("icc_profile") == profile, "Source color profile changed")
        output = opened.copy()
    assets = group["review_assets"]
    with Image.open(paths[assets["overlay"]]) as opened:
        require(opened.format == "PNG" and opened.mode == "RGBA", "Overlay must be RGBA PNG")
        overlay = opened.copy()
    with Image.open(paths[assets["preview_350"]]) as opened:
        require(opened.format == "PNG" and opened.mode == mode, "Preview mode mismatch")
        preview = opened.copy()
    require(source.size == output.size == overlay.size, "Source/output/overlay dimensions differ")
    require(list(source.size) == group["source_dimensions"], "Source dimensions mismatch")
    recomposed = Image.alpha_composite(source.convert("RGBA"), overlay).convert(mode)
    require(recomposed.tobytes() == output.tobytes(), "Overlay does not reconstruct output")
    expected_preview = output.resize((350, max(1, round(source.height * 350 / source.width))), Image.Resampling.LANCZOS)
    require(preview.size == expected_preview.size and preview.tobytes() == expected_preview.tobytes(),
            "350px preview does not match output")
    renderer = group["renderer"]
    for flag in ("source_file_unchanged", "outside_overlay_pixels_identical", "overlay_reconstructs_output"):
        require(renderer.get(flag) is True, f"Renderer check missing: {flag}")
    require(renderer.get("source_dimensions") == list(source.size) and renderer.get("output_dimensions") == list(source.size),
            "Renderer dimensions mismatch")
    text(renderer.get("version"), "renderer.version")
    for field, actual in (("source_mode", source_mode), ("source_color_mode", mode), ("output_mode", mode),
                          ("source_pixel_sha256", hashlib.sha256(source.tobytes()).hexdigest()),
                          ("output_pixel_sha256", hashlib.sha256(output.tobytes()).hexdigest())):
        require(renderer.get(field) == actual, f"Renderer {field} mismatch")
    for field, actual in (("source_rgb_pixel_sha256", hashlib.sha256(source.convert("RGB").tobytes()).hexdigest()),
                          ("output_rgb_pixel_sha256", hashlib.sha256(output.convert("RGB").tobytes()).hexdigest())):
        if field in renderer:
            require(renderer[field] == actual, f"Renderer {field} mismatch")


def load_and_validate_indications(path, ir, *, final_root=None):
    """Resolve manifest-relative assets, or verify copies at an explicit final root."""
    try:
        return _load_and_validate(Path(path), ir, final_root=final_root)
    except IndicationError:
        raise
    except (OSError, ValueError, TypeError, KeyError, AttributeError, OverflowError) as error:
        raise IndicationError(f"Invalid Indication bundle: {error}") from error


def _load_and_validate(path, ir, *, final_root=None):
    safe_path(path.parent, path.name)
    manifest = json.loads(path.read_text(encoding="utf-8-sig"))
    require(isinstance(manifest, dict), "Manifest must be an object")
    require(manifest.get("schema") == "yama-indication/1.0" and
            manifest.get("status") == "APPROVED_FOR_INTEGRATION" and
            manifest.get("annotation_method") == "python-pixel-overlay", "Unapproved Indication manifest")
    meta = ir["meta"]
    payload = copy.deepcopy(ir)
    payload["meta"].pop("ir_sha256", None)
    require(canonical_sha256(payload) == meta["ir_sha256"], "IR digest mismatch")
    require(sha256_file(meta["source_docx"]) == meta["source_docx_sha256"], "Source DOCX digest mismatch")
    require(manifest.get("source") == {key: meta[key] for key in ("source_docx_sha256", "ir_sha256")},
            "Manifest source/IR binding mismatch")
    questions = {q["qid"]: q for section in ir["sections"] for q in section["questions"]}
    original_relatives = {Path(item["path"]) for question in questions.values()
                          for item in question["body"] if item["kind"] == "image"}
    scope = manifest["scope"]
    selected = unique_strings(scope["selected_qids"], "scope.selected_qids")
    require(selected <= questions.keys(), "Unknown scoped qid")
    text(scope.get("selection_reason"), "scope.selection_reason")
    minimum = scope["min_year"]
    require(minimum is None or (isinstance(minimum, int) and not isinstance(minimum, bool)), "Invalid min_year")
    root = Path(final_root) if final_root is not None else path.parent
    paths, hashes, roles = {}, {}, {}

    def asset(value, digest, role):
        require(isinstance(digest, str) and re.fullmatch(r"[0-9a-f]{64}", digest), f"Invalid {role} hash")
        candidate = safe_path(root, value)
        require(role == "source" or Path(value) not in original_relatives,
                f"Derived asset collision with original question image: {value}")
        require(candidate.is_file() and sha256_file(candidate) == digest, f"Missing/changed {role}: {value}")
        if value in paths:
            require(hashes[value] == digest and roles[value] == role == "source", f"Asset collision: {value}")
        else:
            for prior, prior_path in paths.items():
                if candidate.samefile(prior_path):
                    require(role == roles[prior] == "source", f"Asset alias collision: {value}")
            paths[value], hashes[value], roles[value] = candidate, digest, role
        return candidate

    dedup = manifest["deduplication"]
    require(dedup.get("reviewed_before_annotation") is True, "Visual deduplication was not reviewed first")
    text(dedup.get("method"), "deduplication.method")
    occurrences = dedup["occurrences"]
    require(isinstance(occurrences, list) and occurrences, "Missing photo occurrences")
    occurrence_by_id = {}
    actual_coverage = Counter()
    for occurrence in occurrences:
        oid = occurrence["occurrence_id"]
        text(oid, "occurrence_id")
        require(oid not in occurrence_by_id, "Duplicate occurrence_id")
        occurrence_by_id[oid] = occurrence
        qid = occurrence["qid"]
        require(qid in questions and isinstance(occurrence["in_scope"], bool), "Invalid occurrence scope")
        require(not occurrence["in_scope"] or qid in selected, "Occurrence/scope mismatch")
        if not occurrence["in_scope"]:
            text(occurrence.get("exclusion_reason"), "exclusion_reason")
        require(occurrence["relation"] in ("same", "crop", "shared-panel", "distinct"), "Invalid visual relation")
        text(occurrence["visual_basis"], "visual_basis")
        original_paths = [item["path"] for item in questions[qid]["body"] if item["kind"] == "image"]
        require(occurrence["source_image"] in original_paths, "Occurrence image is not in immutable question")
        source = asset(occurrence["source_image"], occurrence["source_sha256"], "source")
        work_source = safe_path(meta["work_root"], occurrence["source_image"])
        require(work_source.is_file() and sha256_file(work_source) == sha256_file(source), "Occurrence source differs from IR attachment")
        if qid in selected:
            actual_coverage[(qid, occurrence["source_image"])] += 1
    expected_coverage = Counter((qid, item["path"]) for qid in selected for item in questions[qid]["body"] if item["kind"] == "image")
    require(actual_coverage == expected_coverage, "Scoped photograph coverage mismatch")
    require({item["qid"] for item in occurrences if item["in_scope"]} == selected,
            "Each selected question must contain an in-scope photograph")
    groups = manifest["groups"]
    require(isinstance(groups, list) and groups, "Missing Indication groups")
    group_ids = set()
    for group in groups:
        gid = group["group_id"]
        require(isinstance(gid, str) and re.fullmatch(r"[A-Za-z0-9_-]+", gid) and gid not in group_ids, "Invalid/duplicate group_id")
        group_ids.add(gid)
        targets = unique_strings(group["target_qids"], "target_qids")
        require(targets <= selected, "Group targets fall outside selection")
        linked = [item for item in occurrences if item["group_id"] == gid and item["in_scope"]]
        require({item["qid"] for item in linked} == targets, "Group occurrence coverage mismatch")
        canonical = occurrence_by_id[group["canonical_occurrence_id"]]
        require(canonical in linked and canonical["source_image"] == group["source_image"] and canonical["source_sha256"] == group["source_sha256"],
                "Canonical occurrence mismatch")
        asset(group["source_image"], group["source_sha256"], "source")
        require(group["output_image"].startswith("동봉 이미지/") and group["output_image"].endswith(".png"), "Output must be a PNG attachment")
        asset(group["output_image"], group["output_sha256"], "output")
        review_assets = group["review_assets"]
        asset(review_assets["overlay"], review_assets["overlay_sha256"], "overlay")
        asset(review_assets["preview_350"], review_assets["preview_sha256"], "preview")
        annotations = group["annotations"]
        require(isinstance(annotations, list) and annotations, "Missing annotations")
        require([a["id"] for a in annotations] == list(range(1, len(annotations) + 1)) and
                all(type(a["id"]) is int for a in annotations), "Annotation ids must be sequential 1..N")
        if len(annotations) > 4:
            text(group.get("annotation_count_justification"), "annotation_count_justification")
        width, height = group["source_dimensions"]
        for annotation in annotations:
            for field in ("feature", "visible_basis"):
                text(annotation[field], field)
            text(annotation["limitation"], "annotation.limitation", empty=True)
            for field in ("start", "end"):
                point = annotation[field]
                require(isinstance(point, list) and len(point) == 2 and
                        all(type(v) in (int, float) and math.isfinite(v) for v in point) and
                        0 <= point[0] < width and 0 <= point[1] < height, "Invalid annotation coordinate")
        records = group["questions"]
        require(isinstance(records, list) and len(records) == len(targets) and {q["qid"] for q in records} == targets,
                "Question-specific explanation coverage mismatch")
        for record in records:
            original = questions[record["qid"]]
            require(record["question_original"] == question_snapshot(original) and record["question_sha256"] == question_sha256(original),
                    "Original question snapshot/hash mismatch")
            lines = record["explanation_lines"]
            require(isinstance(lines, list) and lines, "Missing photo explanation")
            for line in lines:
                text(line, "explanation line")
                require("[!" not in line and "![[" not in line, "Explanation must not inject callouts/images")
            marks = set()
            for line in lines:
                # Only the leading photo label is a mark; inline numbers may name answer choices.
                circled = re.match(r"\s*([①-⑳]+)", line)
                numeric = re.match(r"\s*(\d+)[.)]\s+", line)
                if circled:
                    marks.update(ord(mark) - ord("①") + 1 for mark in circled.group(1))
                elif numeric:
                    marks.add(int(numeric.group(1)))
            require(marks and marks <= set(range(1, len(annotations) + 1)), "Explanation refers to missing annotation number")
            text(record["limitation"], "question.limitation", empty=True)
        evidence = group["source_evidence"]
        require(isinstance(evidence, list) and evidence, "Missing local source evidence")
        for entry in evidence:
            for field in ("source", "location", "text"):
                text(entry[field], f"source_evidence.{field}")
        author, review = group["author_review"], group["review"]
        text(author["author_id"], "author_id")
        text(review["reviewer_id"], "reviewer_id")
        require(review["author_id"] == author["author_id"] and review["reviewer_id"] != author["author_id"], "Review must be independent")
        require(review["verdict"] == "PASS" and review["issues"] == [], "Unresolved visual review")
        for flag in ("source_seen", "full_seen", "preview_350_seen"):
            require(author.get(flag) is True and review.get(flag) is True, f"Visual review missing: {flag}")
        for flag in ("endpoints_checked", "observation_inference_checked"):
            require(review.get(flag) is True, f"Visual review missing: {flag}")
        require(review["payload_sha256"] == group_payload_sha256(group), "Stale review payload hash")
        require(review["source_sha256"] == group["source_sha256"] and review["output_sha256"] == group["output_sha256"], "Review image hash mismatch")
        _check_rasters(group, paths)
    require(all(item["group_id"] in group_ids for item in occurrences if item["in_scope"]), "Occurrence group missing")
    integrated = manifest["integrated_review"]
    require(integrated["verdict"] == "PASS" and integrated["issues"] == [] and
            unique_strings(integrated["groups"], "integrated groups") == group_ids, "Integrated review incomplete")
    return {"manifest": manifest, "manifest_path": path.resolve(), "manifest_sha256": sha256_file(path),
            "assets": [{"path": str(paths[key].resolve()), "relative": key, "sha256": hashes[key]} for key in sorted(paths)],
            "counts": {"occurrences": sum(item["in_scope"] for item in occurrences), "unique_images": len(groups)}}


def indication_callouts(validated, qid):
    result = []
    for group in validated["manifest"]["groups"]:
        for question in group["questions"]:
            if question["qid"] != qid:
                continue
            lines = [f"![[{group['output_image']}|400]]", "", *question["explanation_lines"]]
            limitations = list(dict.fromkeys([a["limitation"] for a in group["annotations"] if a["limitation"]] +
                                            ([question["limitation"]] if question["limitation"] else [])))
            lines.extend(f"**사진 판독의 한계** — {limitation}" for limitation in limitations)
            result.append({"type": "example", "title": "사진 Indication", "lines": lines})
    return result


def annotation_report(validated):
    return {"manifest_path": str(validated["manifest_path"]), "manifest_sha256": validated["manifest_sha256"],
            "artifacts": [{"path": item["path"], "sha256": item["sha256"]} for item in validated["assets"]],
            "counts": validated["counts"], "verdict": "OK"}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    questions = commands.add_parser("question-hashes")
    questions.add_argument("--questions", type=Path, required=True)
    payloads = commands.add_parser("payload-hashes")
    payloads.add_argument("--manifest", type=Path, required=True)
    args = parser.parse_args(argv)
    try:
        if args.command == "question-hashes":
            ir = json.loads(args.questions.read_text(encoding="utf-8-sig"))
            output = [{"qid": q["qid"], "question_original": question_snapshot(q), "question_sha256": question_sha256(q)}
                      for section in ir["sections"] for q in section["questions"]]
        else:
            manifest = json.loads(args.manifest.read_text(encoding="utf-8-sig"))
            output = [{"group_id": group["group_id"], "payload_sha256": group_payload_sha256(group)} for group in manifest["groups"]]
        print(json.dumps(output, ensure_ascii=False, indent=2))
        return 0
    except (OSError, ValueError, KeyError, TypeError) as error:
        print(json.dumps({"verdict": "CHECK", "error": str(error)}, ensure_ascii=False))
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
