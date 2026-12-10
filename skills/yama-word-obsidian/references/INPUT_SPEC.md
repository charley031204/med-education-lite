# Input contract

Use exactly three source roles:

- A validated, question-only Yama `.docx` file is the immutable source of question text, year tags, choices, embedded images, sections, pages/authors metadata, and default order.
- Lecture notes and a class transcript are the answer-evidence sources. Both are required at preflight even when a particular answer ultimately cites only one.
- Do not request Rawmd, an answer-bearing Word file, or web results.

## Accepted Word structure

For a Word file with images, the [shared photograph contract](SHARED_PHOTOS.md) is required. Its source-bound custom part records the original questions, all image aliases, reviewed grouping, actual section headings, and successful Word pagination QC. Parse checks the actual Word bookmarks and section positions before restoring each source leaf. The stable source ID and historical source order do not replace the actual Word display order. Current-professor and other-professor sections remain separate even when they use the same topic or photograph.

The parser recognizes these Word cues:

- Centered 16 pt title: `<subject> <exam> 기출 야마`.
- Centered 11–14 pt subtitle entries: `<topic> (<professor> 교수님)`, optionally separated by `·`.
- A section: bold, unindented, non-centered paragraph at least 12 pt. Use `주제 — 담당교수` when the professor differs from the subtitle.
- A question: bold, unindented paragraph beginning `[25, 23] 질문`. The years become `[25, 23]`; the text after them is the immutable stem.
- Subsequent paragraphs belong to that question until the next section or question. Text and embedded images retain their original order. Images are extracted as `동봉 이미지/base_###.<ext>`.
- A question's indented `※ 출제 이력: 25년 88번 · 23년 76번` line is stored verbatim as `source_history` and restored in the Markdown question header. Missing numbers are never inferred. Merge notices remain in the question body.
- Image tables are traversed in document order, then row/cell order, keeping each label with the image below it. Merged cells are visited once. A table with no preceding question is a fatal structural issue.
- Choice markers are preserved exactly. Accepted leading forms include circled markers (`①`), numeric-dot/parenthesis forms (`1.`, `1)`, `(1)`), and Korean forms (`가)`). Explicit matching language such as `연결하시오` takes priority over generic choice detection.
- A bordered one-cell table whose first line begins `공통지문` is a set question's shared stem. It binds to the next non-empty root paragraph, which must be a question; the Word builder repeats one box per dependent question, so that is the whole binding rule. The first line is the label and the rest is the case text, both immutable. Shared-stem text is not read again as image-table body. A shared-stem box containing an image returns `CHECK` because the text-box IR cannot preserve that image. `parse_report.json` counts bound boxes in `counts.shared_stems` and warns about an unsupported non-image table or a box with no question below it.
- Word manual line breaks become separate ordered body records, so no rendered scalar contains a hidden newline. Recognized embedded-image formats keep usable extensions; an unknown image content type is a fatal parse issue rather than a `.bin` link.

Trailing source suffixes are parser metadata, not stem text: `(p.12)`, `(p.12, 14~15)`, and `(출제: 백승화, 김철수)`. They may appear in either order. The parser records them in `pages` and `authors`.

A subtitle entry keeps a topic that contains the `·` separator, as in `종양이해의 기초 (1)·(2) (강동욱 교수님)`. Split a multi-entry line at ` · ` only when every piece ends with its own `(… 교수님)`. A topic with a single professor and internal separators remains one entry; a partially qualified multi-entry heading remains whole with no inferred professor. Section topics come directly from their section heading.

An editorial block headed by `[정리자 comment]` (also `[복기자 註]`, `[편집자 note]`) is standard front matter, not a malformed question. The parser skips the heading and collects the indented lines that follow it into `editor_notes`, reported in `parse_report.json` and stored in `meta`. Read those notes and fold what matters for the reader — 담당 교수 변경, 표기 규칙, 배열 원칙 — into `comment_lines` under the `**자료 안내**` prefix. The block never becomes question body.

An indented `▸` line *inside* a question is a per-question 정리자 tip, not a choice. The parser strips the marker and moves the text to `question_editor_notes` in `parse_report.json`, keyed by `qid`. These tips routinely reveal the answer, so leaving them in the body would spoil the question; they never become question body and never reach the rendered Markdown. Treat them as one more evidence hint while drafting, ranked below the lecture notes and transcript.

## Merged year-tagged choices

A choice that only some years' 복기 carried is tagged with its own leading year bracket, as in `[25] ③ Alcohol`. Such a line is indented and not bold, so it is provenance metadata rather than a new question. The parser moves the year prefix out of the line's head and keeps the rest of the text immutable. A year-prefixed line that is unindented, or that appears before any question, stays a malformed candidate — the relaxation never swallows a genuinely broken question line.

How the prefix is rewritten depends on whether the line sits in a merge zone. An indented `※ … 선지 통합` line inside a question opens that zone, and the next section or question closes it.

| Position | Input line | Recorded body text | Why |
|---|---|---|---|
| Inside a `※ 선지 통합` zone | `[25] ③ Alcohol` | `· 25년 복기: ③ Alcohol` | The marker repeats one the question already owns; demoting the line to an annotation keeps choice markers unique, which the answer contract requires. |
| Outside such a zone | `[24] 1) 121℃` | `1) 121℃ (24년 복기)` | These tagged lines are the question's only choices, so the marker must stay at the head or the question stops resolving as `객관식`. |

Multi-year prefixes expand to a `·`-joined label, so `[25, 23]` becomes `25년·23년`. Alternate-school tokens keep their own label through the same path.

Compact accepted structure:

```text
미생물학 1차 기출 야마                 (centered, 16 pt)
멸균과 소독 (송창화 교수님)             (centered, 12 pt)
멸균과 소독 — 송창화                    (bold, unindented section)
[25, 23] 피부 소독에 적합한 것은?       (bold, unindented question)
    ① Chlorhexidine
    [embedded image]
    ② Ethylene oxide
```

## Parsing gate

Run `parse --docx BASE.docx --work-dir WORK`. It writes `WORK/questions.json`, `WORK/parse_report.json`, and, where needed, `WORK/동봉 이미지/`. The parse report contains its verdict, section/question/image counts, uncertain `qid`s, warnings, malformed candidates, and fatal reasons. Read this gate before drafting answers and continue only on `OK` with expected counts.

A legacy Word containing images also writes a draft `shared-photos.inventory.json` and returns `CHECK`. Complete the image review and rebuild the question-only Word before continuing. An external approval file does not authorize regrouping the legacy Word inside Obsidian.

The parser binds `questions.json` to the source path, source DOCX SHA-256, and canonical IR SHA-256. `validate-answers`, `emit`, and `qc` recheck those fields so accidental source or working-JSON edits stop the pipeline. This detects ordinary drift; it is not a claim of protection against an actor who can deliberately rewrite every bound artifact and digest.

Stop and correct the Word source when the parser finds no questions, finds an empty question stem, or loses an expected section/question/image. Do not hand-edit `questions.json` to disguise a source-structure problem.

The parser may infer one of `객관식`, `단답형`, `보기형`, `서술형`, or `매칭형`; an uncertain inference is flagged in `type_uncertain` and requires semantic review, not a Word rewrite.

## Source precedence and ordering

For answers, use lecture notes and transcript first. When they conflict, retain both evidence; normally use the professor's direct final transcript statement, and set uncertainty when the conflict remains unresolved.

The displayed default is `--sort year-desc`, sorting each section stably by the latest year in a question's year list, descending; ties retain Word order. `--sort word` preserves `word_order` instead. Neither mode moves a question between sections.

`--min-year <YY>` narrows the answered set: a question stays when `max(years) >= YY` and is dropped whole otherwise. It never trims a surviving question's year list, so pre-cutoff duplicate years stay in the rendered header. Pass the same value to `validate-answers`, `emit`, and `qc`; `qc` records it as `min_year` so `cleanup` re-renders identically. Because 건양대 years are stored as negative offsets, a question tagged only with 건양대 years falls outside any positive cutoff.

Standard textbook material is an exception only for a necessary answer or explanatory claim that neither lecture notes nor transcript supports, including a distractor concept when the correct answer is already known. Check relevant supplied foundational material first; record the specific explanatory gap. It must be disclosed in the detailed tip; it never changes the Word question base.
