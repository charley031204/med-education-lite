# 빌더 입력 형식

`build_docx.py`와 `validate.py docx`가 읽는 파일의 형식이다. 어떤 스크립트로 만들든 이 형식을 지키면 Word가 나온다. 참고 도구 `ingest.py`는 이 형식(IR)을 만드는 한 가지 방법일 뿐이다. 이 형식은 `ingest.py`가 만드는 IR(`yama-ir/1`)과 호환된다. 그래서 아래 필드 외에 `ingest.py`가 더 쓰는 필드는 있어도 되고 없어도 된다.

파일은 다섯이다.

| 파일 | 만드는 쪽 | 빌더 | validate |
|---|---|---|---|
| IR (`ir.json`) | LLM이 설계한 스크립트 또는 `ingest.py` | 필수 | 필수 |
| 계획 (`plan.json`) | LLM | 필수 | 필수 |
| 병합 결정 (`merges.json`) | 후보 수집 스크립트, 결정은 LLM | 선택 | 필수 |
| 교수 연도표 (`prof_years.json`) | LLM | 쓰지 않음 | 선택(`--prof-years`) |
| 판정 근거표 (`judgments.csv`) | LLM | 쓰지 않음 | 선택(`--judgments`) |

명령:

```
python build_docx.py --ir ir.json --plan plan.json --merges merges.json --images "<이미지 폴더>" --out "<폴더 또는 .docx>"
python validate.py docx --ir ir.json --plan plan.json --docx out.docx --merges merges.json
    [--prof-years prof_years.json] [--csv "<문항 CSV>"] [--judgments judgments.csv]
```

`--csv`를 주면 validate가 CSV id 집합과 IR id 집합을 대조한다(WORD_FORMAT §7). `--csv`와 `--judgments`를 함께 주면 CSV의 모든 id가 판정 근거표에 있는지도 확인한다.

## 1. IR

최상위:

| 필드 | 필수 | 뜻 |
|---|---|---|
| `schema` | 필수 | 문자열 `"yama-ir/1"`. 다르면 빌더가 멈춘다 |
| `questions` | 필수 | 문항 목록. 출력 순서는 계획이 정한다 |
| `sources` | 선택 | `[{"rawmd": "<파일 이름>"}]`. 계획에 `meta`가 없을 때 표지 3줄째 기본값(`원본: <이름> · 생성일: <날짜>`)에 쓴다. `sources`와 `meta`가 모두 없으면 3줄째는 `생성일: <날짜>`다 |

문항(`questions[]`):

| 필드 | 빌더 | validate | 뜻 |
|---|---|---|---|
| `id` | 필수 | 필수 | 문항 id. 계획과 병합 결정의 키 |
| `year` | 필수 | 필수 | 인쇄용 연도 표기. `24`, `23(1)`, `23(2)`, `연도미상` 중 하나의 모양이어야 한다(WORD_FORMAT §3.2). 같은 시험 안에서 `23`과 `23(k)`를 섞지 않는다 |
| `stem` | 필수 | - | 문두. 번호 표기와 연도는 빼고 쓴다. 출력할 때 앞에 연도 태그가 붙는다 |
| `lines` | 필수 | 필수 | 문두 뒤의 줄 목록(§1.1) |
| `source_no` | 권장 | 권장 | 시험지 번호. 출제 이력 줄에 쓴다. 없으면 `번호 미상` |
| `order` | 선택 | - | 같은 연도 안의 정렬 순서(작을수록 앞) |
| `round_raw` | 권장 | 권장 | 차수(`1차`, `2차`, `추가시험`). 표지 범위(`합본`)와 연도 표기 검사에 쓴다. 표지 범위는 숫자 차수(`N차`, `2차시`는 `2차`)와 `추가시험`만 센다. `MEQ2` 같은 유형 값과 빈값은 세지 않는다 |
| `type` | - | 권장 | `MCQ`, `MEQ` 등. 연도 표기 검사에서 시험을 구분한다 |
| `rawmd` | - | 필수 | 원본 rawmd 이름. 세트 문항 검사에 쓴다 |
| `heading_path` | - | 권장 | 시험 블록 제목 경로(목록). 세트 문항 검사에 쓴다 |
| `flags` | - | 필수 | 목록. 없으면 `[]` |

### 1.1 줄 (`lines[]`)

| 필드 | 필수 | 뜻 |
|---|---|---|
| `kind` | 필수 | 줄 종류(아래 표) |
| `text` | 대부분 필수 | 출력 문자열. `<u>`, `<sup>`, `<sub>`, `<b>`, `<i>`, `<br>`는 서식으로 출력된다 |
| `print` | 선택 | 기본값 `true`. `false`면 출력하지 않는다 |
| `images` | 이미지 줄 필수 | `[{"file": "<이미지 폴더 안 파일 이름>", "width_px": 600}]`. `width_px`는 없어도 된다 |
| `bold` | 선택 | `true`면 굵게 출력한다 |
| `review`, `trailing` | 선택 | 참고 도구가 붙이는 검토 표시. validate가 경고로만 쓴다 |

| `kind` | 출력 |
|---|---|
| `text` | 본문 줄. 가/나/다, ㄱ/ㄴ/ㄷ 진술 줄은 보기 박스로 모인다 |
| `choice` | 선지. `text`에 선지 표지까지 넣는다(예: `1) 가상 소견`). 들여쓰기 0.5cm |
| `image` | 가운데 이미지. `text`가 있으면 이미지 앞에 그 줄을 먼저 출력한다 |
| `subq`, `heading` | 굵은 줄(MEQ 하위 질문, 블록 안 제목) |
| `note` | `[text]`를 9pt 회색 기울임으로 출력한다 |
| `table_row` | 본문 줄(`text`에 셀을 ` \| `로 이어 쓴다) |
| `answer`, `meta`, `memo` | 출력 금지. `print: false`로 둔다. `print`가 참이면 validate가 실패한다 |
| `correction`, `footer`, `table_sep`, `blank` | 보통 `print: false`로 둔다 |

## 2. 계획 (`plan.json`)

```json
{
  "title": "<과목> <범위> 기출 야마",
  "subtitle": "<주제> (<교수> 교수님)",
  "meta": "<원본·생성일 한 줄, 선택>",
  "comment": ["<녹음정제본의 교수 시험 언급, 선택>"],
  "filename": "<출력 파일 이름, 선택>",
  "arrangement": "<선택. year_page(기본) | lecture_page | custom>",
  "sections": [
    {"kind": "main", "heading": "<주제 헤딩, 선택>",
     "items": [
       {"heading": "24", "page_break_before": false},
       {"ids": ["<id>", "<병합할 id>"], "pages": [3, 4], "author": "<선택>",
        "context": {"label": "<선택>", "text": "<IR에 있는 공통 지문 그대로>", "images": ["<IR 이미지 파일>"]},
        "merge_note": "<선택. 자동 공시 전체를 대신함>",
        "page_break_before": false,
        "basis": "<선별 근거. 출력하지 않음>",
        "override": "<선택. prof_years 기준과 다르게 main에 둔 이유>"}]},
    {"kind": "other", "heading": "타교수 야마", "note": "<선택>", "items": []}
  ]
}
```

- `title`의 `<범위>`는 공백 없는 한 단어다. 계획 문항의 차수(위 `round_raw`의 세는 규칙)가 둘 이상이면 빌더가 범위를 `합본`으로 바꿔 출력하고, 보고서의 `cover_scope_changed`에 기록한다.
- 빌더는 항목을 계획의 순서대로 출력한다. 빌더는 정렬하지 않는다. 배열 기준(출제연도, 강의록 근거 쪽)은 ARRANGEMENT_OUTPUT.md §10에 있다. `pages`는 강의록 근거 쪽이다(문항 CSV의 `page`가 아니다). 근거 쪽을 특정할 수 없는 항목(`p.미상`)에는 `pages`를 쓰지 않는다.
- `arrangement`는 계획이 따른 배열이다. IR 문항의 `order`(같은 연도 안의 정렬 순서)와 다른 필드다. validate는 이 값에 맞춰 섹션마다 순서를 확인하고, 어긋나면 경고(`page_order_breaks`)로 보고한다. 빌더는 이 값을 읽지 않는다.
  - `year_page`(기본, 값이 없을 때): 출제연도 최신순, 같은 출제연도 안에서 강의록 근거 쪽 오름차순. `pages`가 없는 항목은 그 출제연도 묶음의 맨 뒤.
  - `lecture_page`(강의록 순서를 요청받았을 때): 강의록 근거 쪽 오름차순, 같은 쪽이면 출제연도 최신 먼저. `pages`가 없는 항목은 섹션 맨 뒤.
  - `custom`(그 밖의 요청 순서): 순서를 확인하지 않는다.
- 쪽 나눔: 빌더는 첫 섹션 뒤의 모든 섹션 앞에서 새 쪽을 시작한다. 그래서 여러 주제를 한 문서에 담으면 주제마다 섹션을 하나씩 둔다. 한 섹션 안에서 주제가 바뀌면 바뀌는 문항 항목이나 그 주제의 헤딩 항목에 `"page_break_before": true`를 쓴다. 빌더는 그 항목 앞에서 새 쪽을 시작한다. 쪽 나눔은 출력 항목 블록 밖에 들어간다. 섹션의 첫 문항 항목 앞(그 앞의 헤딩 항목 포함)에서는 이 값을 무시한다. 섹션이 이미 새 쪽에서 시작하기 때문이다. validate는 이 위치마다 쪽 나눔이 있는지 확인한다(`topic_page_break_missing`).
- `filename`은 확장자 없이 쓴다. 빌더가 `.docx`를 붙인다. `--out`이 `.docx` 경로면 `filename`은 쓰지 않는다.
- `subtitle`은 `교수님)`으로 끝나야 한다.
- 항목 `ids`가 둘 이상이면 병합이다. 순서는 상관없다. 빌더는 최신 연도 문항을 대표로 출력한다. 이 병합은 `merges.json`에서 `decision: "merge"`인 묶음에 들어 있어야 한다.
- 한 id는 문서 전체에서 한 번만 나온다. `other` 섹션은 `main` 섹션 뒤에 둔다.
- `context.text`는 IR의 어떤 문두나 줄에 글자 그대로 있어야 한다.

## 3. 병합 결정 (`merges.json`)

```json
{
  "ir_sha256": "<ir.json 파일 바이트의 SHA-256>",
  "groups": [
    {"group": "g001", "members": ["<id>", "<id>", "<id>"], "decision": "separate",
     "reason": "<한 줄 근거>", "reviewed_by": "llm",
     "kind": "variant", "hint": "pending", "basis": "<스크립트 메모>", "flags": [],
     "pairs": [{"members": ["<id>", "<id>"], "stem_similarity": 0.98, "text_similarity": 0.97,
                "choice_overlap": 1.0}],
     "images": {"<id>": [{"file": "<파일>", "sha256": "<해시>"}]}},
    {"group": "s001", "members": ["<id>", "<id>"], "decision": "merge",
     "reason": "<한 줄 근거>", "reviewed_by": "llm", "source": "llm"}
  ]
}
```

- `ir_sha256`은 현재 IR 파일과 같아야 한다. IR을 다시 만들면 이 값을 갱신한다.
- 후보 수집 스크립트(참고 도구 `merge_questions.py`)는 모든 묶음을 `"decision": "pending"`, `"reviewed_by": "script"`로 만든다. `hint`, `basis`, `flags`, `pairs`는 읽기 보조다. 결정이 아니다.
- 계획에 구성원이 둘 이상 들어간 묶음에는 `decision`(`merge` 또는 `separate`), 빈칸 아닌 `reason`, `reviewed_by: "llm"`이 있어야 한다. 병합 검토 서브에이전트가 쓴 결정도 `reviewed_by: "llm"`이다.
- 한 후보 묶음에 서로 다른 문항이 섞여 있으면 그 묶음을 `separate`로 두고, 같은 문항끼리 하위 묶음을 추가한다(`"source": "llm"`). 계획의 병합 항목은 `decision: "merge"`인 묶음 하나에 모두 들어 있어야 한다.
- 병합 공시는 자동으로 붙는다.
  - 선지 순서 공시: 구성원의 선지를 정규화한 뒤 유사도로 짝지었을 때, 어느 구성원의 선지 위치 순서가 대표 문항(최신 연도 문항)과 다를 때. 선지 한 글자 차이나 약어 차이가 있어도 짝을 지어 판단한다. 빌더와 validate는 같은 함수(`yama_ir.choice_order_differs`)로 판단한다. 묶음의 `kind`는 공시를 정하지 않는다. LLM이 추가한 묶음에도 `kind`를 쓸 필요가 없다.
  - 이미지 공시: 구성원의 이미지가 서로 다를 때. `images`에 구성원별 `sha256`이 있으면 해시로, 없으면 IR의 이미지 파일 이름으로 비교한다.
  - 계획 항목의 `merge_note`는 자동 공시 전체를 대신한다. 이미지 공시가 필요하면 그 문구도 `merge_note`에 넣는다.
- 빌더는 `members`, `decision`, `images`만 본다. `kind`는 후보 수집 스크립트의 읽기 보조다. `choice_order`는 유사도로 짝지은 선지의 위치 순서가 최신 구성원과 다른 묶음, `identical`은 문두·선지가 같은 묶음, `variant`는 그 밖의 묶음이다. `suggestions`는 이전 형식의 키이고 지금은 항상 빈 목록이다.

## 4. 교수 연도표 (`prof_years.json`, 선택)

```json
{"professor": "<교수>", "topic": "<주제>",
 "years": {"24": "own", "23(2)": "other", "23(1)": "mixed", "연도미상": "unknown"}}
```

- 연도 단위 표다. 연도 단위로 판단할 수 없으면(SELECTION.md §4) `mixed`로 두고 문항 단위 판단을 판정 근거표에 쓴다.
- `main` 항목은 구성원 연도 중 `own` 또는 `mixed`가 하나 있거나 `override`가 있어야 한다. `other` 항목에는 `own` 연도가 없어야 한다.

## 5. 판정 근거표 (`judgments.csv`, 선택)

UTF-8(BOM 허용) CSV, 한 행이 한 문항이다. 문항 CSV의 모든 문항을 한 행씩 쓴다(PROCEDURE.md §5의 3단계, §6의 10). validate는 아래 여섯 열이 있어야 읽는다.

| 열 | 값 |
|---|---|
| `id` | 문항 id |
| `후보` | `예`(후보에 올라 읽고 판정함) 또는 `아니오`(어느 수집 방식에도 걸리지 않음) |
| `분류` | `완전`, `부분`, `애매(근거 부족)`, `애매(원문 불완전)`, `풀리지 않음`. `후보`가 `예`이면 필수 |
| `포함` | `예` 또는 `아니오` |
| `근거` | 포함이면 `강의록 p.N 「인용구」`, 제외면 그 문항의 개별 사유. `후보`가 `예`이면 필수 |
| `강의록 근거 쪽` | 강의록의 쪽 번호(여럿이면 `3;4`, 모르면 `미상`). 포함한 문항은 채운다 |

더 쓰는 열(validate가 읽는 것은 `사용자 확인`과 `자체 판정`뿐): `사용자 확인`(부분·애매 문항에 대한 사용자의 답), `자체 판정`(사용자의 답이 없을 때 LLM의 결정과 한 줄 사유. `포함: <사유>` 또는 `제외: <사유>` 형식으로 쓴다. SELECTION.md §2), `정답 확정 경로`(`직접` 또는 `소거`), `정답 출처`(녹음정제본, 강의록, 외부 지식), `찾은 방식`, `교수 구분`(`해당` 또는 `타교수`), `교수 근거`.

validate `--judgments`의 실패 조건(id 대응만 실패다):
- 계획의 id가 표에 없거나(`plan_ids_not_judged`), 표에서 `포함`이 `예`가 아니다(`plan_ids_not_included`).
- `포함`이 `예`인 행이 계획에 없다(`included_not_in_plan`).
- `--csv`도 주었을 때 CSV id가 표에 없다(`csv_ids_not_judged`).
- 같은 id가 두 번 나온다(`judgments_duplicate_ids`).
- 여섯 열 중 하나가 없다(`judgments_columns_missing`). 이때는 표를 읽지 못하므로 id 대응도 확인하지 못한다.

validate `--judgments`의 경고(판정에 영향 없음. LLM이 읽고 고치거나 보고한다):
- `후보`가 `예`인 행에 `분류`나 `근거`가 비었다(`judged_without_basis`).
- 읽고 판정한 뒤 제외한 행의 사유가 다른 행과 같거나 "위와 같음" 류다(`exclusion_reason_not_individual`).
- 계획의 문항이 `완전`이 아닌데 `사용자 확인`과 `자체 판정`이 모두 비었다(`partial_or_unclear_without_decision`).
- 포함한 행의 `강의록 근거 쪽`이 비었다(`included_without_lecture_page`).
- `자체 판정`의 첫 낱말이 `포함`이나 `제외`가 아니다(`own_decision_value_unknown`).
- `자체 판정`이 `제외`인데 `포함`이 `예`다(`own_decision_conflicts_inclusion`).

## 6. 최소 예시 (가상 문항)

아래 세 파일은 `ingest.py` 없이 손으로 쓴 것이다. 같은 IR이 플러그인 저장소의 `tests/test_yama_chapter_layout.py`(`HAND_IR`)에 있다. 설치된 스킬 폴더에는 이 테스트 파일이 없을 수 있다.

1. 세 블록을 빈 작업 폴더에 `ir.json`, `plan.json`, `merges.json`으로 저장한다. 블록 내용을 글자 그대로 UTF-8(BOM 없음), LF 줄바꿈으로 쓰고, 마지막 `}` 뒤에 줄바꿈 하나를 둔다.
2. `merges.json`의 `ir_sha256`은 이렇게 저장한 `ir.json`의 SHA-256이다. 저장 방식이 달라 값이 다르면 `python -c "import hashlib; print(hashlib.sha256(open('ir.json', 'rb').read()).hexdigest())"`로 다시 계산해 바꾼다.
3. 작업 폴더에서 아래 명령을 돌린다. `<스킬 폴더>`는 이 스킬 폴더의 경로다. 이미지가 없으므로 `--images`에는 작업 폴더를 준다. 빌더는 Windows Word와 `pywin32`로 쪽을 실측한다. 둘이 없으면 결과는 `CHECK`다.

```
python "<스킬 폴더>/scripts/build_docx.py" --ir ir.json --plan plan.json --images . --merges merges.json --out example.docx
python "<스킬 폴더>/scripts/validate.py" docx --ir ir.json --plan plan.json --merges merges.json --docx example.docx
```

두 명령이 모두 `OK`이면 Word에 문두 `[24,22] 가상 질환 A의 특징으로 옳은 것은?`, 출제 이력 `※ 출제 이력: 24년 7번 · 22년 15번`, 선지 순서 공시가 나오고 정답 줄은 나오지 않는다.

`ir.json`:

```json
{
  "schema": "yama-ir/1",
  "sources": [{"rawmd": "가상기출.md"}],
  "questions": [
    {"id": "x-24-07", "year": "24", "source_no": "7", "round_raw": "1차", "type": "MCQ",
     "rawmd": "가상기출.md", "heading_path": ["24 가상과목 1차 MCQ"], "order": 0, "flags": [],
     "stem": "가상 질환 A의 특징으로 옳은 것은?",
     "lines": [{"kind": "choice", "text": "1) 가상 소견 가"},
               {"kind": "choice", "text": "2) 가상 소견 나"},
               {"kind": "answer", "text": "정답: 2)", "print": false}]},
    {"id": "x-22-15", "year": "22", "source_no": "15", "round_raw": "1차", "type": "MCQ",
     "rawmd": "가상기출.md", "heading_path": ["22 가상과목 1차 MCQ"], "order": 1, "flags": [],
     "stem": "가상 질환 A의 특징으로 옳은 것은?",
     "lines": [{"kind": "choice", "text": "1) 가상 소견 나"},
               {"kind": "choice", "text": "2) 가상 소견 가"}]}
  ]
}
```

`plan.json`:

```json
{
  "title": "가상과목 1차 기출 야마",
  "subtitle": "가상 주제 (홍길동 교수님)",
  "sections": [
    {"kind": "main", "heading": "가상 주제",
     "items": [{"ids": ["x-24-07", "x-22-15"], "pages": [3], "basis": "강의록 p.3 「가상 문장」"}]}
  ]
}
```

`merges.json`:

```json
{
  "ir_sha256": "dfba1de195ad8ce2373f4ff24fcc16bc5d773c8a935a6bcfb8e7388c83651126",
  "groups": [
    {"group": "s001", "members": ["x-24-07", "x-22-15"], "decision": "merge",
     "reason": "문두와 선지 집합이 같고 선지 순서만 다름", "reviewed_by": "llm", "source": "llm"}
  ],
  "suggestions": []
}
```

## 7. `ingest.py`와의 관계

- 빌더는 IR 형식에 묶여 있다. 묶인 지점은 `schema` 값, 문항의 `id`·`year`·`stem`·`lines`, 줄의 `kind`·`text`·`print`·`images`다. 입력 구조는 바꾸지 않았다.
- `year`는 빌더가 계산하지 않는다. IR을 만드는 쪽이 WORD_FORMAT §3.2대로 정한다. `ingest.py`는 `yama_ir.assign_year_labels`로 제안하고 애매한 시험을 `year_review`에 남긴다.
- `ingest.py`는 문항 블록을 다음 제목 줄에서 끊는다. 제목 줄 뒤에 같은 문항의 선지가 이어지는 입력(INPUT_SPEC §3)에서는 IR을 고치거나 다른 방법으로 IR을 만든다.
