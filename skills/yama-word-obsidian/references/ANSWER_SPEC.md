# Answer contract

Read [EXPLANATION_QUALITY.md](EXPLANATION_QUALITY.md) before drafting and semantic QC. Every option needs an explanation based on its own properties, and every answer needs a separate concept synthesis.

Create `answers.json` beside the temporary `questions.json`. It is working data used for validation and emission, not a final deliverable. Every rendered scalar must be one physical line; use arrays for multiple lines.

```json
{
  "comment_lines": [
    "**수업 주제** — 멸균과 소독의 원리",
    "**시험 포인트** — 피부 소독제 구분",
    "**시험 포인트** — 고압증기멸균 조건"
  ],
  "answers": []
}
```

`comment_lines` must contain 3–8 nonempty lines, each beginning `**수업 주제**`, `**시험 포인트**`, or `**자료 안내**`.

Use `**자료 안내**` for what the Word's `[정리자 comment]` block tells the reader about the material itself rather than about the subject: 담당 교수 변경 이력, 연도 병합·미복기 같은 표기 규칙, 문항 배열 원칙. The parser hands those lines to you as `editor_notes`; carry over the ones a reader needs and drop pure bookkeeping.

## Required answer record

Each Word `qid` has exactly one answer record. Use these common fields:

| Field | Contract |
|---|---|
| `qid` | Existing immutable question ID, such as `q001`. |
| `type` | One of `객관식`, `단답형`, `보기형`, `서술형`, `매칭형`; match a certain parsed type. When `type_uncertain` is true, this is the semantically resolved final type used by validation, rendering, and QC. |
| `coverage` | `complete`, `partial`, or `conflict`. |
| `lecture_evidence` / `transcript_evidence` | Arrays of `{ "location": "...", "text": "..." }`. Provide at least one internal source unless justified `partial` coverage has a limitation. |
| `standard_textbook_used` | Boolean. `true` only for a proven supplied-material gap. |
| `warning` | Optional short, one-line alert. Required for textbook-backed `partial` and `conflict` records. |
| `limitation` | Exact supplied-material gap; required when textbook material is used. |
| `textbook_supplement` / `textbook_source` | What the standard textbook adds and its truthful source label; both required when textbook material is used. Include edition/page precision only when it is verified from an available textbook. Otherwise use a discipline/chapter-level label. |
| `uncertain` | Boolean. Set true when a conflict remains unresolved; the output says `**정답 불확실**`. |
| `explanation_callouts` | Array of focused child boxes after the primary tip; a concept synthesis is required for new/revised answers (optional in the schema for legacy compatibility). Each record is `{ "type": "info" | "example" | "important", "title": "...", "lines": ["..."] }`. Include at least one `info`, `example`, or `important` box that teaches the tested concept beyond the individual option judgments. |

For `complete`, do not use standard textbook material. For `partial`, use it only when **both** lecture notes and transcript lack a needed answer or explanatory claim. A known correct answer does not remove a gap in a distractor concept. For `conflict`, include evidence from both sources and a warning; do not use textbook material to hide the conflict.

### Objective and matching questions

For final `객관식` or `매칭형`, add:

- `correct`: nonempty list of correct markers, for example `["①"]`.
- `correct_text` and `answer_overview`: nonempty one-line strings.
- `choices`: one record for every immutable choice marker, exactly once: `{ "marker": "①", "verdict": "O" | "X", "label": "...", "explanation": "..." }`.
- `essay_lines`: `[]`.

### Subjective questions

For final `단답형`, `보기형`, or `서술형`, `essay_lines` must be a nonempty array of one-line Markdown answer points. Keep objective-only fields present as empty values where a stable local template helps, but do not invent choice records.

## Answer readability contract (strict)

Apply these rules to the primary `[!tip] 답안`. They are required answer structure, not optional polishing.

### 1. Comparisons use Markdown tables

When an answer compares two or more concepts, do not leave the comparison as prose. Use a table with one row per comparison axis.

```json
"essay_lines": [
  "두 이뇨제의 비교는 다음과 같다.",
  "| 항목 | Thiazide | Loop 이뇨제 |",
  "|---|---|---|",
  "| **작용 부위** | DCT | TAL |",
  "| **Ca²⁺ 방향** | 재흡수 증가 | 배설 증가 |"
]
```

### 2. Enumerations use consistent `①②③` structure

Give parallel items the same grammatical shape: `번호 + 핵심어 — 설명`.

```json
"essay_lines": [
  "이뇨제의 핵심 부작용은 다음과 같다.",
  "① **저칼륨혈증** — 원위부 Na⁺ 전달 증가로 발생한다.",
  "② **대사성 알칼리증** — 체액 수축과 H⁺ 배설 증가로 발생한다.",
  "③ **이독성** — 고리이뇨제에서 특히 주의한다."
]
```

### 3. Mechanisms use an arrow flow

Show the main causal sequence in one scan-friendly line and bold the tested step.

```json
"essay_lines": [
  "Acetazolamide는 근위세뇨관의 탄산탈수효소 억제제이다.",
  "**CA 억제** → HCO₃⁻ 재흡수 감소 → 요중 HCO₃⁻ 증가 → **대사성 산증**"
]
```

### 4. Bold the tested terms

Bold drug classes, diseases, structures, enzymes, transporters, directions, values, and stages that function as grading keywords. Do not bold whole paragraphs.

### 5. Begin with a definition or overview

The first line states the answer or defines the subject before details. Do not make the reader infer the conclusion from the final line.

### 6. Keep physical lines scannable

- Each `essay_lines` or explanation-callout body line is at most 140 characters.
- Three or more subjective lines must visibly use at least one table, list/numbering, arrow flow, or bold lead label.
- The renderer inserts blank quote lines when prose changes into a table, list, or flow block.
- For objective questions, each choice is rendered as a separate bullet with `(O)` or `(X)`.

## Concept synthesis and explanation callouts

The primary tip contains the answer and option-level explanations. Every new or revised answer also has a distinct concept synthesis in `explanation_callouts`: one or two lines, a small table, or a mechanism flow, normally `info` titled `핵심 개념`. This teaches the principle or distinction rather than repeating the answer. Additional boxes remain optional; the legacy JSON schema stays compatible.

| Type | Use |
|---|---|
| `info` | Mechanism or background explanation |
| `example` | A concrete example or application |
| `important` | A high-value exam distinction or trap |

```json
"explanation_callouts": [
  {
    "type": "info",
    "title": "핵심 개념",
    "lines": ["NaCl 재흡수 감소 → 세뇨관 내 삼투압 증가 → 이뇨"]
  }
]
```

Do not use `abstract`, `check`, `cite`, or arbitrary callout types here. `🧠 암기 포인트` remains intentionally excluded. The renderer owns the single collapsed evidence callout.

## Photo indication explanations

For in-scope histology/IHC photographs, follow [INDICATION_SPEC.md](INDICATION_SPEC.md). The durable indication manifest owns numbered marks, question-specific `explanation_lines`, observation limits, and independent visual review. Do not insert annotation embeds into `explanation_callouts` to bypass that manifest. Photo explanations supplement the primary tip and the separate concept synthesis; they do not replace either.

Explain what each referenced number visibly identifies and how that observation bears on this question's actual options. Keep visible observation separate from an inference supported by the supplied RAW and transcript PART 1. Never invent a microscopic feature from the expected diagnosis. An IHC-negative endpoint must point to the relevant visible cells or structure, not a blank background. If the image cannot establish a requested feature or staining interpretation, state that limitation beside the relevant explanation and retain any answer uncertainty.

## Evidence, conflict, and textbook discipline

The lecture note and transcript are evidence, not interchangeable background knowledge. Cite their locations precisely enough to find the relevant passage. If they agree, draft from that evidence alone.

When they conflict, show both positions. Prefer the professor's direct final statement in the transcript when it clearly resolves the contradiction. Otherwise use `coverage: "conflict"`, `uncertain: true`, and a concise warning; the renderer preserves both detailed source positions in the collapsed evidence callout.

Full lecture and transcript evidence is rendered in a collapsed `[!cite]- 근거` child callout after the answer. Keep `answer_overview`, choice explanations, and `essay_lines` focused on solving the question; do not paste evidence quotations into those fields.

Do not use web search. A standard textbook is permitted only after confirming that the supplied lecture notes **and** transcript lack the specific claim needed to determine or explain the answer, an option, or the concept synthesis. Check relevant supplied foundational material first. Even with a settled answer key, a distractor-definition gap qualifies; record the exact gap instead of claiming the whole question is unresolved. `coverage` must then be `partial`, `standard_textbook_used` must be `true`, and `warning`, `limitation`, `textbook_supplement`, and `textbook_source` must all be nonempty. The warning says only that a limitation exists; all details belong in the output's `[!tip]`. Never invent an edition, page, or chapter title: include that precision only when verified from an available standard textbook, otherwise give a truthful discipline/chapter-level source label.

## Complete objective example

```json
{
  "qid": "q001",
  "type": "객관식",
  "correct": ["①"],
  "correct_text": "Chlorhexidine",
  "answer_overview": "피부와 점막에 적용할 수 있는 소독제임.",
  "lecture_evidence": [{"location": "교안 p.14", "text": "피부·점막 소독제"}],
  "transcript_evidence": [],
  "coverage": "complete",
  "standard_textbook_used": false,
  "warning": "",
  "limitation": "",
  "textbook_supplement": "",
  "textbook_source": "",
  "uncertain": false,
  "explanation_callouts": [{"type": "info", "title": "핵심 개념", "lines": ["소독제는 사용 대상과 작용 범위를 함께 구분한다. **피부 소독**과 **열에 약한 기구의 기체 멸균**은 적용 대상이 다르다."]}],
  "choices": [
    {"marker": "①", "verdict": "O", "label": "Chlorhexidine", "explanation": "세포막을 손상시키고 잔류 효과가 있음."},
    {"marker": "②", "verdict": "X", "label": "Ethylene oxide", "explanation": "기체로 열에 약한 기구를 멸균하는 데 사용한다. 인체 피부에 직접 바르는 소독제가 아니므로 피부 소독이라는 조건에 맞지 않는다."}
  ],
  "essay_lines": []
}
```
