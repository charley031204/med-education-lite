# Changelog

## 1.1.0 — 2026-12-10

### Simplified `transcript-study-pdf` Architecture & Enhanced Readability
- **Drastically reduced Python boilerplate:** Removed 6 heavy/redundant scripts (`build_word_font.py`, `font_support.py`, `pdf_to_docx.py`, `prepare_study.py`, `word_to_pdf.py`, `merge_studies.py`) and the 7.4 MB `StudyRidi9-Regular.ttf` asset, replacing the rigid run-level JSON cage with a clean ~210-line `render_study.py` + `paginate_study.js` pipeline that lets the LLM author clean semantic HTML directly.
- **Enhanced readability layout guidelines & styling (`SKILL.md`, `references/renderer.md`, `assets/study.css`):**
  - Explicit guidance and CSS support for **Bullets (`<ul>`)**, **numbered lists (`<ol>` — `1.`, `2.`, `3.` with automatic cross-page `start` continuation)**, and **multi-line table cells (`<td>` with `<p>`, `<br>`, `<ul>`, `<ol>`)**.
  - Added clean semantic highlight and lecture-only status badge classes (`.hl-q`, `.hl-exam`, `.badge-q`, `.badge-exam`, `.badge-note`).
- Verified end-to-end with real Chromium A4 PDF rendering (RIDIBatang-9), `pdf2docx` editable DOCX export, and PyMuPDF bookmark PDF merging.

## 1.0.0 — 2026-12-10

### Synced Upstream Skills (`Med-education-plugin` v1.4.6 / `e25cb74`)
- Synchronized `pdf-to-rawmd`, `yama-chapter-word`, `med-transcript-polish`, and `yama-word-obsidian` directly from `Med-education-plugin` `v1.4.6` (`origin/main`).
- Replaced renamed `transcript-pdf-study` with `transcript-study-pdf` based on `Med-education-plugin` `v1.4.6`.

### Upgraded `transcript-study-pdf` for Med Education Lite
- **Friendly explanatory tone:** Replaced stiff bullet-heavy phrasing with natural, readable explanatory prose that connects background, mechanism, and clinical comparison while preserving every medical fact, term, value, condition, exception, and table cell.
- **Complete lecture + transcript coverage:** Expanded reading and bidirectional completeness QC from PT2-only lookup to full lecture (RAW MD / all pages, tables, figures) + full transcript (PART 2 + PART 1 instructor comments).
- **Lecture-only class-coverage annotations:** Kept every lecture-only item in the study guide without omission while explicitly tagging whether it was omitted in class (`[강의록 수록 · 수업 미언급]`), marked low-priority/reference-only by the professor (`[강의록 수록 · 교수 참고/비중 낮음 언급]`), or excluded from the exam (`[강의록 수록 · 교수 시험 제외 언급]`), grounded strictly in PART 1 statements.
- **Proactive lecture image insertion by default:** Changed `render_study.py` so `include_images` defaults to `true` (explicit `"include_images": false` still disables images when text-only is requested) and updated `SKILL.md` / `references/renderer.md` to actively embed relevant lecture figures alongside their explanations.

### Self-Contained `yama-question-answer`
- Moved `references/answer-principles.md` and `scripts/question_index.py` into `skills/yama-question-answer/` so the skill works independently without legacy Lite scripts.
- Extended `question_index.py` to support both block-anchor rawmd (`**Q. N. ...** ^id`) and legacy organizer integrated RAW formats alongside Word and Obsidian question banks.

### Packaging & Verification
- Added semver `1.0.0` across `plugin.json`, `.claude-plugin/plugin.json`, and `.claude-plugin/marketplace.json`.
- Updated `requirements.txt`, `README.md`, `AGENTS.md`, `docs/pipeline.md`, and regression tests (`tests/test_qa_lite.py`, `tests/test_plugin_sync.py`).
