---
name: yama-word-obsidian
description: Use when converting a validated question-only Yama Word document into an explained Obsidian question bank using supplied lecture notes and a class transcript, including numbered histology/IHC photo indications, or exporting an existing Obsidian question bank to question-only Word.
---

# Yama Word Obsidian

Create an Obsidian 해설집 from a validated **question-only** Yama Word file, supplied lecture notes, and a class transcript. The Word file is the immutable question base; the lecture sources are the answer evidence. Do not require Rawmd or an answer-bearing Word file.

## Preflight and parsing

For any Word containing photographs or other images, read [the shared photograph contract](references/SHARED_PHOTOS.md). Word must already contain the complete reviewed photo manifest and successful measured QC. Obsidian preserves that grouping. A legacy image Word produces inventory data with `CHECK`; rebuild and verify the question-only Word before continuing. Do not approve a later Obsidian-only regrouping. No-photo Word keeps the existing workflow.

Before parsing, read [the input contract](references/INPUT_SPEC.md). Confirm that the Word file is the validated question-only source, and that both lecture notes and transcript are available. Do not retype, normalize, reorder, or supplement the Word-derived question content by hand.

Resolve the installed Skill root once for this task, then run the parser:

```powershell
$YAMA_SKILL_ROOT = "<absolute directory containing the currently loaded plugin SKILL.md>"
python "$YAMA_SKILL_ROOT\scripts\yama_word_obsidian.py" parse --docx BASE.docx --work-dir WORK
```

Read `WORK/parse_report.json` before opening `questions.json`. Continue only when its verdict is `OK` and its section/question/image/shared-stem counts and uncertain IDs agree with the source. A 세트형 question whose stem opens with `상기` is unanswerable without its `공통지문` box, so a shared-stem count of zero in a Word file that has set questions is a source-structure problem, not an empty field. Stop and repair the Word structure when it reports a fatal reason, malformed candidate, missing content, or unexpected count. Treat both JSON files as temporary working data, not deliverables; do not hand-edit `questions.json` because later provenance gates bind it to the source Word.

Replace the placeholder with this loaded plugin skill's actual directory. The `to-word` renderer imports the sibling packaged `yama-chapter-word` layout engine from that same plugin's `skills` directory; do not redirect the command to a separate local skill copy.

## Draft grounded answers

Before drafting `answers.json`, read [the answer contract](references/ANSWER_SPEC.md) and [the explanation quality standard with a failure and correction example](references/EXPLANATION_QUALITY.md). Work in batches of **at most ten** questions: locate lecture-note and transcript evidence, draft structured answers, then validate and repair only the reported `qid`s.

- Use lecture notes and transcript as the primary evidence.
- Never use web search.
- Explain each option through its own relevant properties and connect them to why it fits or fails the stem. Do not substitute answer-key matching or “not the intended answer” for an explanation.
- Use a standard textbook only for a specific answer or explanatory claim missing from **both** supplied sources, including a distractor concept even when the correct answer is known. Mark it `partial`, keep the warning short, and place the exact gap, supplement, and truthful source inside the detailed tip.
- When lecture notes and transcript conflict, disclose both. Normally prefer the professor's direct final statement in the transcript; if that does not resolve the conflict, mark the answer uncertain.
- Apply the answer contract's readability rules exactly: comparisons become Markdown tables, enumerations use consistent `①②③` structure, mechanisms use `→`, key terms are bold, and subjective answers begin with a definition or overview.
- Every new or revised answer needs a separate concept synthesis beyond option-by-option explanations: one or two lines, a small table, or a causal flow in `explanation_callouts` (normally `info` titled `핵심 개념`; `example` or `important` when more suitable). Do not create `🧠 암기 포인트` or answer-level `[!abstract]`.
- Keep the primary `[!tip] 답안` focused on the answer. Full lecture/transcript quotations are rendered later in the collapsed `[!cite]- 근거` child callout.

Validate each batch:

```powershell
python "$YAMA_SKILL_ROOT\scripts\yama_word_obsidian.py" validate-answers --questions WORK/questions.json --answers WORK/answers.json
```

Do not proceed while the command returns `CHECK`.

## Histology and IHC photo indications

For in-scope histology/IHC photographs, include numbered **사진 Indication** by default. Read [INDICATION_SPEC.md](references/INDICATION_SPEC.md) before visual inventory or delegation. Apply professor exclusions only when the user requests them; do not infer a universal scope rule from a previous case.

Verify the Word-approved originals, crops, and shared panels **before** annotation. Assign those disjoint canonical-image groups to bounded authors, each receiving the original questions/options and local RAW plus transcript PART 1 evidence. Reuse one annotated canonical image with the union of supported marks. A new identity disagreement returns `CHECK` and requires correction at the Word stage. Render through `render_indication.py`; independent reviewers inspect the original, full result, and existing 350px review preview, checking arrow endpoints and each question's explanation. Final original and annotation embeds use `|400`; inspect the actual 400px Obsidian display. Keep limited observations honest.

After integrated QC passes, delegate final Obsidian integration to **exactly one** agent. It consumes the approved durable manifest and runs canonical `emit` and `qc` with `--indications`; authors must not append Markdown independently. Keep the manifest, original/derived images, and review assets after cleanup. No-photo work follows the existing commands below without a manifest. For an existing bank, use retained source Word/answers and canonical re-emission to a candidate; if those are unavailable, report the limitation rather than bypassing QC with an append patch.

## Emit and verify

Before emitting or reviewing Markdown, read [the output contract](references/OUTPUT_SPEC.md). Default display order is `--sort year-desc`: stable latest-year-first inside each section, ties keeping Word order. Pass `--sort word` to preserve the raw Word order instead. Neither mode moves questions across sections.

To restrict the 해설 to recent exams, pass `--min-year <YY>` to `validate-answers`, `emit`, and `qc` with the same value. A question survives when the latest year in its year list is at least that value, and it is dropped whole otherwise. A surviving question keeps its full year list, so a `[21, 20, 19]` question still renders all three years. Answers are then required only for in-scope questions.

```powershell
python "$YAMA_SKILL_ROOT\scripts\yama_word_obsidian.py" emit --questions WORK/questions.json --answers WORK/answers.json --out OUTPUT.md --sort year-desc
python "$YAMA_SKILL_ROOT\scripts\yama_word_obsidian.py" qc --questions WORK/questions.json --answers WORK/answers.json --md OUTPUT.md --sort year-desc --report WORK/qc_report.json
```

Photo-indication runs add `--indications OUTPUT.indications.json` to **both** commands, using the approved durable manifest. See [INDICATION_SPEC.md](references/INDICATION_SPEC.md) for its executable assembly sequence and review gates.

The scripts own question preservation, ordering, Markdown structure, answer-callout separation, nested-callout separators, table shape, readability gates, and deterministic QC. Use the explanation quality standard’s post-writing questions for semantic review: verify each distractor’s actual concept and exclusion reason, the separate concept synthesis, evidence fit, and unresolved conflicts. Counts and deterministic QC alone cannot pass semantic explanation quality.

Publish only when QC reports `"verdict":"OK"`. Then, and only then, remove its verified temporary artifacts with the exact recorded work directory:

```powershell
python "$YAMA_SKILL_ROOT\scripts\yama_word_obsidian.py" cleanup --work-dir WORK --qc-report WORK/qc_report.json
```

Keep the final Markdown, `.shared-photos.json` when present, and every original alias in `동봉 이미지/`. With photo indications, also retain the approved indication manifest and its durable review assets; follow the additional visual and native Obsidian checks in [INDICATION_SPEC.md](references/INDICATION_SPEC.md).

## 매칭형 세트 정리

매칭형은 **공통 발문과 보기를 공유하면서, 대상별로 알맞은 답을 대응시키는 소문항 묶음**이다. 진단법뿐 아니라 용어–정의, 기생충–감염형·감염경로 등도 해당할 수 있으며, 기존 유형 표기보다 실제 문제 구조로 판단한다.

- 같은 시험·세트에서 대상만 바뀌어 나뉜 항목은 하나의 `[!question] [매칭형]`으로 묶는 방식을 우선 고려한다. 공통 발문·보기는 한 번만 두고, 대상은 소문항 목록으로 정리한다. 주제만 비슷하거나 보기·발문·출제 맥락이 다르면 별도로 유지해도 된다.
- 보기는 `> > [!quote] 보기` 안에 한 항목씩 배치하고, 앞뒤는 부모 깊이의 빈 줄 `>`로 구분한다. `보기: 1) …`처럼 제목과 첫 선택지를 붙이지 않는다. 진단법·인체감염형처럼 보기군이 둘이면 각각 이름을 붙여 분리한다.
- 통합해도 원래 소문항 번호·연도·문구·이미지와 소문항별 답안·근거·불확실성의 대응은 보존한다. 해설도 한 부모 콜아웃 아래에서 대상별로 구분해 읽기 쉽게 정리한다.
- 기존 Markdown을 다듬을 때도 이 원칙을 적용한다. Word 기반 변환에서는 원본·`questions.json`을 임의로 고치거나 QC를 우회하지 않는다. 현재 렌더러/QC가 해당 통합을 지원하지 않으면 그 한계를 알리고, 자동 변환에도 반영됐다고 주장하지 않는다.

## Existing Markdown to question-only Word

For this reverse conversion, read the shared [Word output specification](../yama-chapter-word/references/OUTPUT_SPEC.md), identified as `yama-print/1.0.7`. It is also the required format baseline for future 2.0 upgrades.

```powershell
python "$YAMA_SKILL_ROOT\scripts\yama_word_obsidian.py" to-word --md INPUT.md --out OUTPUT.docx
```

The renderer preserves question order, the complete section heading, shared stems, original question numbers in `※ 출제 이력`, and merge notices. It removes answer blocks and display-only Markdown emphasis. The shared layout engine arranges images, checks block heights and measures actual Word pagination; inspect `OUTPUT.layout-qc.json`. Missing images, text/count mismatches, overflow, or unavailable Word measurement return `CHECK` and a nonzero exit status. A saved DOCX alone is not completion.

Use byte-level duplicate evidence such as `image_dup` when present. Equal image bytes establish only file identity; they do not establish whether two exam years reused a photo or whether upstream extraction copied it. Keep that origin unconfirmed. Do not invent year-specific image differences in a merge notice, and do not trim source attachments automatically.

## Stop conditions and handoff

Stop rather than inventing an answer when Word parsing is structurally wrong, answer validation cannot resolve a `qid`, a claimed textbook supplement is not a proven internal-evidence gap, or QC is not `OK`.

Report the final Markdown path, selected sort mode, QC verdict/counts, and any `partial`, `conflict`, or uncertain question IDs. Do not claim that the source Word was changed.
