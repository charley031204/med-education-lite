# Shared photograph contract — 1.3.4

Question-only Word owns the photograph inventory and grouping decision. The shared engine is the sibling `yama-chapter-word/scripts/shared_photos.py`. Obsidian consumes the manifest embedded in the validated Word package. It does not make a second grouping decision.

## Parse and migration

The embedded package binds the Word XML, relationships, media, complete original-image aliases, original question records, group plan, and Word QC. Parse verifies those bindings, the actual bookmark text, section headings, image assignments, and successful Word measurement before restoring immutable question records. Stable source IDs remain separate from display order: `--sort word` follows the actual Word bookmark sequence. A group cannot cross actual Word section positions, including current-professor and other-professor boundaries. No-photo leaves and shared stems remain part of the question base.

A legacy Word containing images produces its immutable parser IR and a draft `shared-photos.inventory.json`, but its parse report is `CHECK` and the CLI exits nonzero. This is inventory output, not an approved conversion. Complete the full photograph review, rebuild and measure the question-only Word through `yama-chapter-word`, then parse that reviewed Word. Do not attach a later Obsidian-only grouping to the old Word. A no-photo Word follows the existing workflow.

If an image cannot be inventoried, the report records `photo_inventory_failed`. Fix or inspect that source before review. Do not replace the source image to make the check pass.

## Display and preservation

The display plan may combine several source questions into one `[공통사진 문항]` parent. Show each shared canonical original once at the parent head. Each source question remains its own nested question and answer with its original type, history, stem, choices, source image positions, and answer correspondence. Replace only an approved shared-image occurrence with `공통 사진 A 참조`; keep a private image in the source subquestion. Show any reviewed `display_notes` directly beneath the photograph.

Keep each question's full explanation, uncertainty, evidence, and concept synthesis. Show a common annotation image once at the parent end, while retaining its question-specific interpretation inside each subquestion's answer. Use one approved annotation per Word photograph group. The image's canonical source must agree with the Word plan. A mismatch returns `grouping_drift` and requires a Word rebuild or corrected annotation review; never silently regroup.

All original and annotation image embeds use `|400`. Full-resolution source and annotation bytes remain unchanged. The existing `yama-indication/1.0` 350px review preview remains a review asset; it is not embedded instead of the full-resolution PNG. Inspect the actual 400px Obsidian result during final native verification.

`--sort word` and `--sort year-desc` place a parent at its first member's sorted position and preserve that sorted member order. A parent never crosses a section. `--min-year` projects the approved group onto surviving questions without changing the identity decision; one survivor renders as an ordinary question. The survivor retains its complete source year list.

## QC and durable files

QC restores each shared reference to its original image occurrence before comparing the immutable question records. The source image counts therefore remain occurrence counts: `counts.images_ir` and `counts.images_md` must match even when fewer images are displayed. `shared_photos.displayed_images` records actual original-plus-annotation embeds, and parent and source-leaf counts are separate.

Canonical equality checks the entire rendered Markdown, including nesting, image placement, display notes, width, labels, and explanations. A modified reference, dropped leaf, moved answer, changed original alias, or stale review must fail. Photo recognition and clinical claims still require independent visual review; deterministic tests do not approve those claims.

Emission retains `OUTPUT.shared-photos.json` beside the Markdown. It includes the source IR, approved Word plan, selected sort/filter, and exact Markdown digest. All source aliases remain in `동봉 이미지/`, including aliases not displayed after grouping. Cleanup validates the durable sidecar and final image bytes before removing temporary parser files. Keep the shared-photo sidecar and any indication sidecar/review assets permanently.

## Reverse conversion

Grouped Markdown requires its matching `.shared-photos.json`. Reverse conversion validates the sidecar, restores source leaves, and calls the same shared Word renderer. A parent is not a new source question. The output must pass the normal measured Word QC.

Legacy Markdown with images and no shared-photo sidecar produces `.photo-review.json` and `CHECK`, without creating a DOCX. Use that inventory to rebuild a reviewed source Word through `yama-chapter-word`. Missing source images are reported before review. A no-photo Markdown keeps the existing reverse conversion.

The renderer supports a complete source set in a different display order. A filtered subset currently requires a separately source-bound projection review and returns `CHECK`; it must not silently restore filtered questions or emit a partial Word with the original full-set manifest.
