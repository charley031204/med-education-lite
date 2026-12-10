# Output contract

Version 1.3.4 adds the [shared photograph contract](SHARED_PHOTOS.md). It intentionally extends the flat hierarchy below only for Word-approved common-photo parents. Source subquestions keep their own question/answer pairs at one deeper level, and QC reconstructs original image occurrences. All original and annotation embeds in this mode use `|400`. Legacy no-photo output remains unchanged. Keep the durable `.shared-photos.json` sidecar for QC, cleanup, and reverse conversion.

The final deliverable is one Obsidian Markdown file plus the referenced `동봉 이미지/` attachments copied beside it. A photo-indication run also retains its approved manifest and the provenance/review assets listed in that manifest; these are durable sidecars, not temporary parse data. The renderer—not manual editing—owns structural prefixes, separators, question text, choices, and image placement.

For `to-word`, use the shared [Word output specification](../../yama-chapter-word/references/OUTPUT_SPEC.md), `yama-print/1.0.7`. Future 2.0 upgrades must preserve that baseline. The Word stem uses a parseable year-only tag such as `[25,23]`; its separate `※ 출제 이력` line preserves the original complete year/question-number header. An existing source history also survives the Word → Markdown header and is checked by Markdown QC. Do not manufacture numbers for older Word files without that line.

Reverse conversion preserves shared-stem text boxes and merge notices, ignores leading blank lines before a stem, and strips display-only emphasis consistently when comparing source-derived text with the saved DOCX. An image inside a shared-stem box returns `CHECK` before output because the text-box renderer cannot preserve it. The comparison covers all ordered text lines, including table cells, plus the original Markdown/parsed/Word question counts. The `.layout-qc.json` report also carries the shared engine's actual pagination, image and original-attachment checks; `CHECK` is not a completed conversion. Byte-identical image files do not prove which exam years used the photo: keep upstream duplication versus actual reuse unconfirmed.

## Required opening and hierarchy

The file begins exactly as follows. Do not add an AI-draft line or a reference-file line.

```markdown
> [!quote] 공지
> 본 자료의 저작권은 **KAISTUDY**에 있습니다.
>
> > [!abstract] 정리 Comment
```

The following 3–8 `comment_lines` continue at the same nested depth as `> > …`. After that, use a section heading, `---`, then each question. Questions use the five standard type labels `객관식`, `단답형`, `보기형`, `서술형`, and `매칭형`:

```markdown
## 멸균과 소독 (송창화 교수님)

---

> [!question] [객관식] 25년 · 23년
> 피부 소독에 적합한 것은?
> ① Chlorhexidine
> ![[동봉 이미지/base_001.png]]
> ② Ethylene oxide

> [!answer]- 해설
> …
```

The empty line immediately before `[!answer]` is unquoted. This closes the question callout and makes the answer a sibling box. A line containing only `>` in that position is invalid because it keeps the answer inside the question. Inside an answer, parent-depth `>` blank lines remain required between child callouts.

A question that carries a shared stem opens with its box, then a parent-depth `>` line, then the stem. The label and case text are copied from the Word table without edits, and it is one of the two nested `[!quote]` boxes the linter accepts:

```markdown
> [!question] [객관식] 25년
> > [!quote] 공통지문 — 25본1 Q.5~7  (원문: 25본1 Q.5)
> > 30세 남자가 외요도구가 헐어서 노란색의 고름이 나오고 있었다.
>
> 상기 세균의 감염증에 대한 옳은 설명은?
> 가) …
```

QC compares each box against the source and reports `shared_stem_mismatch`, with `counts.shared_stems_ir` and `counts.shared_stems_md` recording both sides.

## Statement box (보기)

Older Word files keep a question's `가) … 나) …` statements inside the stem paragraph, so the stem renders as one unreadable run of text. When a stem carries such a list, the renderer puts the leading question text on its own line and moves the statements into a nested `[!quote] 보기` box, one statement per line, with a parent-depth `>` line on each side:

```markdown
> [!question] [객관식] 23년 20번
> 미코플라스마과에 속한 세균의 특성으로 옳은 것을 모두 고르시오.
>
> > [!quote] 보기
> > 가) 페니실린에 내성을 가지고 있다.
> > 나) 그람염색이 되지 않는다.
>
> 1) 가, 나
> 2) 가
```

This is a display split, not an edit. The IR stem is unchanged, every statement is a slice of the same characters in source order, and rejoining the head and statements with single spaces restores the stem exactly. Markdown QC, the linter, and `to-word` all rejoin the box before comparing, so `ir_sha256` and the Word round-trip are identical to the previous format; no existing bank needs migrating, and re-emitting one only changes its line breaks.

The split is deliberately conservative. It requires at least two markers that start at `가` and run consecutively through `가나다라마바사아자차카타파하`, each marker followed by whitespace, and a nonempty head before the first marker. Any stem that fails one of those conditions renders whole, because splitting on a stray `가.` would rewrite immutable question text. A 보기 box must stand directly below its stem; in the shared-stem position it has no stem to rejoin onto, and the linter reports `statement_box_position`.

Use `---` after every section heading and between adjacent questions. The default `year-desc` is stable latest-year-descending within each section; use `word` to preserve the source Word order. Neither mode moves a question across sections.

The permitted answer container is `> [!answer]- 해설`, with its primary content nested under `> > [!tip] 답안`. Do not add `[!check]`, `🧠 암기 포인트`, or answer-level `[!abstract]` callouts. There is exactly one answer container and exactly one primary tip per question.

For newly authored or revised answers, include a separate concept synthesis after the primary tip: one or two lines, a small table, or a flow that teaches the tested principle beyond individual options. Use `info` titled `핵심 개념` by default; see [EXPLANATION_QUALITY.md](EXPLANATION_QUALITY.md) for the failure example and semantic QC. The renderer retains legacy compatibility and can render zero or more focused `[!info]`, `[!example]`, or `[!important]` child callouts from `explanation_callouts`, followed by at most one collapsed `[!cite]- 근거` child. Every pair of child callouts is separated by a parent-depth blank line `>`.

## Photo indication output and compatibility

The optional `--indications` manifest follows [INDICATION_SPEC.md](INDICATION_SPEC.md). For each approved group linked to a question, canonical emission adds this child after the existing concept callouts and before the collapsed evidence child:

```markdown
> > [!example] 사진 Indication
> > ![[동봉 이미지/indication_group01.png|400]]
> >
> > ① **관찰 소견** — 이 문항에서 해당 소견이 갖는 의미.
> > **사진 판독의 한계** — 이미지가 뒷받침하는 범위와 필요한 한계.
>
```

The manifest supplies the actual numbered explanations and any limitation. The example above is a shape, not reusable medical content. Several questions may share one canonical annotated PNG. In a common-photo parent, show that image once and retain each question's explanation in its own answer. Private images stay in their source subquestion; approved shared-image references reconstruct their original positions during QC. Original bytes remain unchanged. Embed full-resolution annotations at `|400`; preview and overlay files remain review assets and are never embedded as substitutes.

QC compares the whole canonical output, including these children. Its optional top-level field has the fixed shape `annotations={manifest_path, manifest_sha256, artifacts:[{path,sha256}], counts:{occurrences,unique_images}, verdict:"OK"}`. It binds the whole manifest and all durable review/provenance files, and checks the actual final attachment bytes. Original question-image counts retain their existing meaning. Without a manifest, legacy digest keys and rendering stay unchanged; omitting the manifest when re-emitting a managed annotated destination fails rather than silently dropping its indications.

Cleanup reloads the bound manifest, validates canonical output and all durable hashes, and preserves the manifest, original images, derived images, and review assets. Any changed explanation, coordinate, image, or review artifact requires fresh review and QC before cleanup. Reverse `to-word` conversion excludes the complete answer containers, including indication content, while retaining original question images. Static `OK`, independent visual `PASS`, and native Obsidian verification are separate results; none implies the others.

## Warning and tip rule

Warnings are optional. Use one only for `partial` textbook-backed or `conflict` answers, and keep it a short alert. It must precede the tip and be separated from it by a parent-depth blank line exactly as below:

```markdown
> [!answer]- 해설
>
> > [!warning] 주의
> > 제공 자료만으로는 ⑤를 확정할 수 없음.
>
> > [!tip] 답안
```

Put all limitation, textbook supplement, source attribution, and conflict detail inside `[!tip]`; never put that detail in `[!warning]`.

## Complete answer shapes

### Internal evidence only

```markdown
> [!answer]- 해설
>
> > [!tip] 답안
> > **정답 ① Chlorhexidine**
> >
> > 피부와 점막에 적용할 수 있는 소독제임.
> >
> > - ① (O) **Chlorhexidine** — 세포막을 손상시키고 잔류 효과가 있음.
> > - ② (X) **Ethylene oxide** — 열에 약한 기구용 기체 멸균제임.
>
> > [!important] 시험 포인트
> > 피부·점막 소독제와 기구 멸균제를 구분한다.
>
> > [!cite]- 근거
> > **강의록 근거** — 교안 p.14 「피부·점막 소독제」
```

## Primary tip readability

The primary tip follows the same strict readability contract as `exam-bank-generator`:

- comparisons use Markdown tables rather than prose;
- enumerations use parallel `①②③` items;
- mechanisms use `→` flow lines;
- tested terms, values, directions, and stages are bold;
- subjective answers begin with a definition or overview;
- physical answer lines stay at or below 140 characters;
- prose, table, list, and flow blocks are separated by blank nested quote lines.

The collapsed evidence callout stores full lecture/transcript quotations. Do not append long evidence lines to the visible primary tip.

### Proven supplied-material gap with standard-textbook supplement

```markdown
> [!answer]- 해설
>
> > [!warning] 주의
> > 제공 자료만으로는 ⑤를 확정할 수 없음.
>
> > [!tip] 답안
> > **정답 ⑤ X**
> >
> > **제공 자료의 한계** — 강의록과 전사본 모두 ⑤의 판별 근거를 제공하지 않음.
> >
> > **표준교과서 보충** — ⑤는 해당 분류 기준에 맞지 않음을 확인함.
> > 출처: 표준 의학미생물학 교과서 — 해당 분류 원칙 단원
```

Use edition and page details only when they are verified from an available standard textbook. Otherwise keep the source truthful at the discipline/chapter level; never fabricate citation precision.

### Lecture/transcript conflict

```markdown
> [!answer]- 해설
>
> > [!warning] 주의
> > 강의록과 수업 전사본의 진술이 충돌함.
>
> > [!tip] 답안
> > **정답 불확실**
> >
> > 강의록과 전사본의 결론이 달라 정답을 확정할 수 없음.
>
> > [!cite]- 근거
> > **강의록 근거** — 교안 p.18 「A로 정리」
> > **전사본 근거** — 00:42:10 「최종적으로는 B로 기억하세요」
```

For conflict records, keep the short warning and answer status visible while preserving both supplied-source positions in the collapsed evidence callout. If the professor's direct final transcript statement resolves the conflict, retain both source positions but set the answer from that statement; otherwise mark it uncertain.
