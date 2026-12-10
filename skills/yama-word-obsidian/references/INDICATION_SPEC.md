# Photo indication contract

Schema: **`yama-indication/1.0`**. This supplements the existing answer/output contracts; it does not change original questions or `yama-print/1.0.7`.

In plugin 1.3.4, the [shared photograph contract](SHARED_PHOTOS.md) makes the reviewed Word manifest the grouping authority. Verify the existing identity decisions rather than creating independent Obsidian groups. The output uses `|400` and shares each common annotation image once; source snapshots, per-question explanations, and the legacy 350px review-preview schema remain intact. A different grouping or canonical source returns `CHECK`.

## Scope and responsibility

Include numbered indications for histology/IHC photographs in the user's selected scope. Carry the same year filter through answer validation, emission, and QC. Professor exclusions are task-specific, never a universal rule. A document with no in-scope photographs needs no manifest and keeps the existing workflow.

Use only the supplied lecture RAW and transcript **PART 1** for medical interpretation. No web search. Preserve the exact original questions, options, photographs, incomplete recollections, and uncertainty. A photograph can illustrate a visible feature without establishing the diagnosis or answer; keep this limit beside the claim.

The coordinator owns scope, the visual inventory, group assignments, integrated review, and handoff. Several bounded authors own disjoint image groups and their question-specific explanations. Independent reviewers own visual approval. After integrated approval, spawn **exactly one final Obsidian writer** to run canonical emission, QC, and native verification. Authors and reviewers do not independently append Markdown.

## 1. Inventory before annotation

Open every relevant original photograph before assigning groups. Directly compare apparent duplicates, crops, and shared panels. File hashes and image features can find candidates; neither establishes visual equivalence or historical exam reuse. Record each occurrence with its original `qid`, path, digest, relation, and visual basis. Each `scope.selected_qids` entry must have an in-scope photograph. Inventory every image in those questions, including diagrams: set a non-photo occurrence to `in_scope: false` with a nonempty `exclusion_reason` describing the manual classification. Do not silently omit it. Every excluded occurrence needs that reason, including occurrences from unselected questions retained for comparison.

Choose one existing canonical photograph per visually established group. Its numbered marks are the **union of useful, actually visible features** needed by all linked questions; reuse that same full-resolution annotated PNG. Each question receives its own explanation of the relevant numbers. Several distinct groups may serve one question.

A crop/shared-panel relationship does not prove that all needed features exist in the chosen photograph. If the Word canonical photograph cannot support the union, report the mismatch and revise the Word review before proceeding. Do not create a composite, transplant coordinates, or infer missing anatomy. Preserve every original question photograph as an immutable attachment; approved common references change only its display location.

Each author receives immutable question snapshots/options, original images, the selected canonical image, deduplication rationale, and the relevant RAW/PART 1 excerpts with locations. Bound assignments by image group and supplied evidence; do not ask every author to reread the entire bank.

## 2. Author and render a group

Prefer 1–4 useful marks. More than four requires a nonempty `annotation_count_justification` and must remain readable at 350px. A numbered circle is the `start`; the narrow arrow tip is the `end`. Both use original-image pixel coordinates. The end must land on the actual feature, not merely its neighborhood. For a negative IHC observation, point to representative visible cells or the relevant structure, never an empty lumen or blank background. Do not claim visible gene alterations or an IHC score that the photograph and supplied evidence cannot establish.

Write one physical line per `explanation_lines` item. Explain the observation, its relevance to this question's options, and any inference separately. Reference only mark numbers that exist. Record limits both in the appropriate annotation/question and, when necessary, in the answer's existing uncertainty fields. Photo explanations supplement the answer and `핵심 개념`; they do not replace either.

Begin each numbered photo explanation with its marker (`①` or `1)`/`1.`).
Choice numbers later in that line refer to the original options; the validator
does not treat those inline numbers as additional image marks.

Use the packaged deterministic Python renderer. It preserves source dimensions and file bytes, changes only pixels under a transparent RGBA overlay, and supersamples only that overlay. No generative image editing, recoloring, sharpening, or source resampling. The 350px preview is a separate review derivative. RGB/RGBA, grayscale, and palette sources are decoded into RGB or RGBA with transparency retained; unsupported color modes/multiframe sources fail instead of silently changing photographic colors. Pixel hashes concern decoded pixels, not encoded-file identity.

Place the final original attachments beside the planned bank with exactly their parsed names and bytes. Keep group JSONs and review assets in a bank-specific durable sidecar directory, outside the parser's temporary `WORK`. For a bank `OUTPUT.md`, an example layout is:

```text
OUTPUT.md
OUTPUT.indications.json
동봉 이미지/base_001.png
동봉 이미지/indication_G01.png
OUTPUT.indications/groups/G01.json
OUTPUT.indications/review/G01_overlay.png
OUTPUT.indications/review/G01_350.png
```

The renderer takes a **flat authoring record**, not the whole manifest. This is valid JSON; replace the example coordinates and descriptive placeholders only after inspecting the actual image. The numeric example assumes a source larger than 600 × 400 and is not a medical endpoint recommendation.

```json
{
  "group_id": "G01",
  "canonical_occurrence_id": "o001",
  "target_qids": ["q001"],
  "source_path": "../../동봉 이미지/base_001.png",
  "annotations": [
    {
      "id": 1,
      "start": [120, 90],
      "end": [240, 210],
      "feature": "<직접 확인한 구조>",
      "visible_basis": "<원본에서 실제로 보이는 형태>",
      "limitation": "<이 사진만으로 확정할 수 없는 사항, 없으면 빈 문자열>"
    }
  ],
  "annotation_count_justification": "",
  "questions": [
    {
      "qid": "q001",
      "explanation_lines": ["① **관찰 소견** — <이 문항의 선지 판단과 연결되는 설명>"],
      "limitation": "<필요한 판독 한계, 없으면 빈 문자열>"
    }
  ],
  "source_evidence": [
    {"source": "lecture RAW", "location": "<파일·페이지>", "text": "<실제 근거 발췌>"},
    {"source": "transcript PART 1", "location": "<파일·해당 구간>", "text": "<실제 근거 발췌>"}
  ],
  "output_image": "../../동봉 이미지/indication_G01.png",
  "overlay_mask": "../review/G01_overlay.png",
  "preview_350": "../review/G01_350.png",
  "author_review": {
    "author_id": "author-G01",
    "source_seen": false,
    "full_seen": false,
    "preview_350_seen": false
  }
}
```

```powershell
python "$YAMA_SKILL_ROOT\scripts\render_indication.py" --group OUTPUT.indications/groups/G01.json
```

Relative paths resolve against that group JSON's directory, never the installed script directory. Rendering updates the record with absolute artifact paths and `renderer` metadata. Keep that metadata intact when building the manifest. It includes source/output modes and dimensions, file/pixel hashes, overlay/preview hashes, and saved-image checks: `source_file_unchanged`, `outside_overlay_pixels_identical`, and `overlay_reconstructs_output`. These tests do not establish anatomical correctness. Set each author-review flag to true only after the author has inspected that actual view.

## 3. Build the durable manifest without hand-computing hashes

The inventory is author-reviewed JSON with this shape. Include all visually inventoried occurrences, and list the actual selected question IDs rather than guessing them from filenames.

```json
{
  "scope": {"selected_qids": ["q001"], "selection_reason": "user-selected scope", "min_year": null},
  "deduplication": {
    "reviewed_before_annotation": true,
    "method": "direct visual comparison; optional hash/feature aids",
    "occurrences": [
      {
        "occurrence_id": "o001", "qid": "q001",
        "source_image": "동봉 이미지/base_001.png",
        "source_sha256": "<filled by the builder below>",
        "group_id": "G01", "relation": "distinct",
        "visual_basis": "<actual visual comparison finding>", "in_scope": true
      }
    ]
  }
}
```

`relation` is `same`, `crop`, `shared-panel`, or `distinct`. Paths in the finished manifest use forward slashes, are relative to its directory, remain within that directory tree, and survive cleanup. Source images must correspond to the original question attachments. Preserve ordinary Korean filenames, spaces, and bracketed labels such as `[2차]`. Derived images use distinct PNG names; overlay and preview files are review assets, never replacements for the full-resolution embed. Do not use traversal, links, aliases, or colliding output names.

The following assembly script is an example task-local helper, saved as `WORK/build_indication_manifest.py`; it does not approve any medical claim. It copies full immutable question dictionaries from the parser, uses the packaged hash helpers, and converts rendered group paths to durable relative paths. Save inventory JSON as `WORK/indication_inventory.json` and use the layout above.

```python
import argparse
import copy
import hashlib
import json
import sys
from pathlib import Path

p = argparse.ArgumentParser()
p.add_argument("--skill-root", type=Path, required=True)
p.add_argument("--questions", type=Path, required=True)
p.add_argument("--inventory", type=Path, required=True)
p.add_argument("--groups", type=Path, required=True)
p.add_argument("--out", type=Path, required=True)
a = p.parse_args()
sys.path.insert(0, str(a.skill_root.resolve() / "scripts"))
from indications import question_snapshot, question_sha256, group_payload_sha256

def read(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))

def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()

root = a.out.resolve().parent
root.mkdir(parents=True, exist_ok=True)
ir = read(a.questions)
questions = {q["qid"]: q for s in ir["sections"] for q in s["questions"]}
manifest = read(a.inventory)
manifest.update({
    "schema": "yama-indication/1.0",
    "status": "DRAFT",
    "annotation_method": "python-pixel-overlay",
    "source": {k: ir["meta"][k] for k in ("source_docx_sha256", "ir_sha256")},
    "groups": [],
    "integrated_review": {"verdict": "PENDING", "groups": [], "issues": []},
})
for occurrence in manifest["deduplication"]["occurrences"]:
    path = (root / occurrence["source_image"]).resolve(strict=True)
    path.relative_to(root)
    occurrence["source_sha256"] = digest(path)

for group_path in sorted(a.groups.glob("*.json")):
    work = read(group_path)
    def asset(field):
        path = Path(work[field])
        path = (path if path.is_absolute() else group_path.parent / path).resolve(strict=True)
        return path.relative_to(root).as_posix(), digest(path)
    group = {k: copy.deepcopy(work[k]) for k in (
        "group_id", "canonical_occurrence_id", "target_qids", "annotations",
        "annotation_count_justification", "questions", "source_evidence",
        "renderer", "author_review",
    )}
    group["source_image"], group["source_sha256"] = asset("source_path")
    group["source_dimensions"] = work["renderer"]["source_dimensions"]
    group["output_image"], group["output_sha256"] = asset("output_image")
    overlay, overlay_sha = asset("overlay_mask")
    preview, preview_sha = asset("preview_350")
    group["review_assets"] = {
        "overlay": overlay, "overlay_sha256": overlay_sha,
        "preview_350": preview, "preview_sha256": preview_sha,
    }
    for record in group["questions"]:
        question = questions[record["qid"]]
        record["question_original"] = question_snapshot(question)
        record["question_sha256"] = question_sha256(question)
    group["review"] = {
        "verdict": "PENDING", "payload_sha256": group_payload_sha256(group),
    }
    manifest["groups"].append(group)

a.out.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
```

```powershell
python WORK/build_indication_manifest.py --skill-root "$YAMA_SKILL_ROOT" --questions WORK/questions.json --inventory WORK/indication_inventory.json --groups OUTPUT.indications/groups --out OUTPUT.indications.json
python "$YAMA_SKILL_ROOT\scripts\indications.py" question-hashes --questions WORK/questions.json
python "$YAMA_SKILL_ROOT\scripts\indications.py" payload-hashes --manifest OUTPUT.indications.json
```

The two inspection commands print question snapshots/digests and group payload digests; they do not grant approval or alter review flags. `question_original` is the entire immutable parsed question dictionary, including ordered body records. Its hash is SHA-256 of UTF-8 JSON with `ensure_ascii=False`, `sort_keys=True`, `separators=(",", ":")`, and `allow_nan=False`. The manifest's source hashes come from `ir.meta`: `ir_sha256` is the parser's canonical bound IR hash, **not the raw questions.json file hash**.

`review.payload_sha256` hashes the entire group using the same canonical JSON rule, excluding only the top-level `review` and `author_review` fields. Thus source, target IDs, immutable question snapshots, annotations, explanations, evidence, limitations, renderer metadata, paths, and artifact hashes are bound. There is no self-hash cycle. A change to any bound field invalidates the previous approval. The final QC separately binds the whole manifest file and actual durable artifact bytes.

## 4. Independent review and the integration gate

Give the independent reviewer the original, full-resolution result, 350px preview, overlay, original question/options, evidence, and current group record. The reviewer must be a different agent from the author. For each mark, inspect the actual arrow endpoint and the visible basis at full size; at 350px inspect numbers, readability, overlaps, and whether arrows obscure the intended feature. Check each linked question's explanation and distinguish observation from inference. Recheck deduplication coverage and original preservation during integrated review.

A reviewed group uses this complete record; replace the example digest/identities with the actual inspected payload and agents. Never set a view flag for an unopened artifact.

```json
{
  "reviewer_id": "reviewer-G01",
  "author_id": "author-G01",
  "verdict": "PASS",
  "payload_sha256": "<current packaged payload-hashes result>",
  "source_sha256": "<group source_sha256>",
  "output_sha256": "<group output_sha256>",
  "source_seen": true,
  "full_seen": true,
  "preview_350_seen": true,
  "endpoints_checked": true,
  "observation_inference_checked": true,
  "issues": []
}
```

Fix a failed group, rerender if needed, rebuild its bound fields, and obtain independent re-review. Re-running the assembly example resets approvals deliberately; restore only reviews completed against the current payload. The renderer retains existing review fields on rerender, but retained records do not make changed content approved.

Diagnostic uncertainty and review quality are separate. An uncertain answer or limited image **may pass** when the marked observations are defensible and limitations are explicit. Missing review, unsupported claims, incorrect endpoints, unreadable output, stale hashes, or unresolved review issues cannot pass.

Only after all groups pass and the coordinator checks their integration, set `status: "APPROVED_FOR_INTEGRATION"` and `integrated_review: {"verdict": "PASS", "groups": ["G01"], "issues": []}` using the exact complete group-ID list. No additional user approval gate is introduced.

## 5. Exactly one final writer

The final writer consumes approved answers and the durable manifest. It does not change medical content or generate a second set of arrows. Use the same `--sort` and optional `--min-year` for both commands; the manifest scope must agree with the selected questions.

```powershell
python "$YAMA_SKILL_ROOT\scripts\yama_word_obsidian.py" emit --questions WORK/questions.json --answers WORK/answers.json --indications OUTPUT.indications.json --out OUTPUT.md --sort year-desc
python "$YAMA_SKILL_ROOT\scripts\yama_word_obsidian.py" qc --questions WORK/questions.json --answers WORK/answers.json --indications OUTPUT.indications.json --md OUTPUT.md --sort year-desc --report WORK/qc_report.json
```

Canonical emission places one `[!example] 사진 Indication` child per linked group after existing concept children and immediately before `[!cite]- 근거`. It embeds `![[동봉 이미지/indication_G01.png|350]]`, followed by that question's numbered explanation and necessary `사진 판독의 한계`. The original question body/images remain untouched. The same group asset is reused across its linked questions.

Do not smuggle image embeds into `explanation_callouts`, append children after emission, remove schema checks, or waive `canonical_output_mismatch`. Omitting `--indications` when re-emitting a managed annotated bank must fail instead of silently dropping annotations. Existing-bank edits require retained source Word/answers and canonical re-emission to a candidate. Changed images need distinct asset names or an isolated candidate directory; a collision is not permission to overwrite an existing attachment or unrelated sidecar. If reconstruction cannot preserve the bank, keep the original intact and report the precise limitation. Preserve unrelated metadata through supported mechanisms; do not claim unsupported round-trip preservation.

## 6. Verification, delivery, and cleanup

The validator binds selected IDs, immutable questions, visual inventory coverage, useful annotations, explanations, finite in-bounds coordinates, independent PASS records, and every source/result/review hash. It rejects missing/unknown/repeated IDs, stale payloads, source/output aliases, path escapes, and collisions with originals. Static checks cannot judge tissue morphology or substitute for the independent reviewer.

QC's optional top-level field is exactly:

```text
annotations = {
  manifest_path, manifest_sha256,
  artifacts: [{path, sha256}],
  counts: {occurrences, unique_images},
  verdict: "OK"
}
```

`artifacts` binds the durable files required for provenance/review, including original, derived, overlay, and preview assets. QC verifies final attachment bytes, not just authoring paths. `counts.occurrences` counts in-scope occurrences; `counts.unique_images` counts canonical groups. Original question-image counts retain their original meaning. Without a manifest, this field is absent and legacy digest keys/rendering remain unchanged. Canonical emission retains the manifest as `<bank-stem>.indications.json` beside the bank; keep its relative asset tree intact.

Before delivery, open the actual Markdown in native Obsidian. Verify original and derived embeds load, the full result displays at 350px, numbers remain legible, the indication is inside the answer immediately before evidence, and all original question text/options/images are preserved. Save evidence of the rendered checks. Report static `OK`, independent visual `PASS`, and native verification separately; a successful command or screenshot of one question is not all-question verification.

```powershell
python "$YAMA_SKILL_ROOT\scripts\yama_word_obsidian.py" cleanup --work-dir WORK --qc-report WORK/qc_report.json
```

Cleanup reloads the bound manifest and verifies canonical output and all durable hashes before deletion. Any post-QC mutation blocks cleanup. Keep the final Markdown, final original/derived attachments, manifest, and review assets. The original question Word remains the source. Reverse question-only `to-word` excludes entire answer containers, including indications, while preserving original question photographs.
