# 구조화 입력과 실행

렌더 경로는 `study.json → 작업용 HTML → Chromium PDF → pdf2docx DOCX`다. 기준 PDF에는 동봉 `assets/study.css`의 1.3.5 디자인과 `assets/RIDIBatang-9.otf`를 사용한다. Word 재출력은 DOCX 검수를 위한 별도 PDF이며 기준 PDF를 덮어쓰지 않는다. HTML·JSON·변환 로그·QA 이미지는 작업 폴더에 두고, 최종 출력 폴더에는 납품 PDF와 DOCX만 둔다.

## 실행 환경과 명령

Python의 `python-docx`, `Pillow`, `PyMuPDF`, `pdf2docx`, `playwright`, `fonttools`와 Playwright Chromium이 필요하다. Word QA 경로에는 Windows Word와 `pywin32`가 필요하다. Word가 없으면 headless LibreOffice로 QA PDF를 만든다. Codex에서는 `load_workspace_dependencies`로 이용 가능한 런타임을 먼저 확인한다. Chromium이 없으면 해당 Python 환경에서 `python -m playwright install chromium --only-shell`로 설치한다.

```powershell
python scripts/render_study.py "<작업폴더>/study.json" --output "<출력폴더>/<강의명>_PT2_정리본" --work-dir "<작업폴더>/render" --converter word
```

`--output`에는 확장자 없는 경로를 지정한다. 기존 산출물 수정 요청이 있을 때만 `--overwrite`를 쓴다. `--converter word|libreoffice`는 DOCX를 QA PDF로 재출력할 변환기를 선택한다. LibreOffice 경로를 지정해야 하면 `--soffice <실행파일>`을 추가한다. `--converter`를 생략해 QA PDF가 없으면 Word 시각 검수는 미완료다.

Word는 새 비가시 인스턴스에서 파일 API로만 실행한다. 기존 사용자 Word 프로세스를 닫거나 전경 창·포커스·마우스를 조작하지 않는다. PDF→DOCX를 실제로 시도한 뒤 변환 오류가 나거나 글꼴·내용·레이아웃 검수에 미달한 경우에만 같은 JSON과 확정 PDF의 페이지 구성으로 편집 가능한 DOCX를 복원한다. 실패 근거와 대체 방법을 남기고, 대체 DOCX의 편집 가능성과 전 페이지 재출력을 검수한다. 변환을 시도하지 않았거나 단순히 익숙하다는 이유로 다른 경로를 먼저 쓰지 않는다.

### PDF와 Word의 글꼴

PDF는 원본 `RIDIBatang-9.otf`를 사용한다. Word는 `assets/StudyRidi9-Regular.ttf`의 family `StudyRidi9`를 사용한다. 이 OFL 파생 글꼴은 원본의 글자 폭·기준선·줄간격 metrics와 문자 매핑을 보존한다. CFF에서 TrueType 윤곽으로 변환하므로 원본과 윤곽 데이터가 바이트 단위로 같지는 않다. 원본 OTF는 변경하지 않는다.

`font_support.py`가 DOCX에 전체 TTF를 임베드한다. 별도 시스템 폰트 설치는 하지 않는다. Word 16.0에서 미설치 상태의 한글·영문 재출력을 확인한 방식이며, 다른 편집 앱도 같은 방식으로 처리한다고 가정하지 않는다. 최종 DOCX 재출력에서 실제 글꼴·줄바꿈·표 배치를 확인한다. 글꼴과 함께 동봉한 `FONT-LICENSE.txt`를 유지한다.

## 기본 JSON

경로는 `study.json`의 위치를 기준으로 해석한다. 로컬 절대경로도 허용한다. `transcript`, `lecture`, `question_sources`에는 검색 가능한 UTF-8 텍스트를 지정한다. 원본 PDF가 있으면 필요한 강의·기출 텍스트를 정확히 추출하고 원본 페이지를 확인한다. 아래 내용은 형식을 설명하는 예시이며 실제 의학 근거가 아니다.

```json
{
  "title": "검체 비교 학습 정리",
  "transcript": "transcript.md",
  "lecture": "lecture.md",
  "question_sources": ["questions.md"],
  "originals": ["lecture.pdf"],
  "include_images": true,
  "keywords": [{
    "runs": [{"text": "검체 A"}],
    "grounding": [{"source": "transcript.md", "quote": "검체 A는 조건 1에서 관찰한다.", "locator": "PART 2 검체 비교"}]
  }],
  "key_summary": [{
    "runs": [{"text": "검체 A는 조건 1에서 관찰한다."}],
    "grounding": [{"source": "lecture.md", "quote": "검체 A는 조건 1에서 관찰한다.", "locator": "p. 2"}]
  }],
  "sections": [{
    "title": "검체 관찰 조건",
    "blocks": [{
      "type": "paragraph",
      "runs": [{
        "text": "검체 A는 조건 1에서 관찰한다.",
        "evidence": [{"kind": "question", "source": "questions.md", "quote": "검체 A의 관찰 조건은?", "locator": "24 Q1", "match_reason": "문항이 검체 A의 관찰 조건을 묻는다."}]
      }]
    }]
  }]
}
```

- `sections[].blocks`는 `paragraph`, `bullet`, `heading`, `blockquote`, `card`, `flow`, `table`, `image`를 지원한다. 문단·제목·카드·강조 박스에는 `runs`를 둔다. `card`와 `flow`에는 선택형 `title`을 둘 수 있다. 각 run은 일반 문자열 `text`, 선택형 `bold`, 선택형 `evidence`를 가진다. 문자열 안의 HTML/Markdown은 해석하지 않는다.
- 문장 내부의 강제 개행은 거부한다. 문단을 나누고 실제 줄바꿈은 레이아웃 엔진에 맡긴다. 전체 글자 간격을 음수로 줄이거나 본문을 지나치게 작게 만들어 맞추지 않는다.
- 표는 `{"type":"table","rows":[[[{"text":"검체"}],[{"text":"조건"}]],[[{"text":"A"}],[{"text":"1"}]]]}` 형식이다. 첫 행은 머리글이다. 셀마다 run 목록을 사용해 근거별 색을 유지한다. 열은 2–4개이며 모든 행의 열 수가 같아야 한다. 큰 셀은 사실을 유지하면서 여러 표·본문으로 나눈다.
- 이미지는 `{"type":"image","path":"동봉 이미지/figure.png","caption":"그림 1. 검체 비교 (강의록 p. 3)","alt":"왼쪽 A와 오른쪽 B","source":{"source":"lecture.md","quote":"그림 1. 검체 비교","locator":"p. 3"}}` 형식이다. `include_images`는 기본값이 `true`이며 학습 이해에 도움이 되는 강의록 그림을 적극 삽입한다. 사용자가 텍스트만 요청한 경우에만 `"include_images": false`를 지정한다(`false`일 때 이미지 블록이 있으면 검증이 거부한다). 실제 그림을 열어 확인하고 종횡비·원래 라벨·캡션을 보존한다. RAW MD의 `![[동봉 이미지/...]]` 이미지를 넣을 때는 `source.quote`에 해당 RAW MD의 실제 캡션·설명 또는 이미지 임베드 구절을 적는다.
- 강의록에만 수록된 내용의 수업 반영 상태는 내용 누락 없이 본문에 유지하면서, 소절 단위라면 `card`(예: `{"type":"card","title":"강의록 수록 · 수업 미언급 (p. 14)","runs":[...]}` 또는 `title:"강의록 수록 · 교수 참고/비중 낮음 언급 (p. 18)"`)로, 문장·항목·표 셀 단위라면 인라인 표기(`[강의록 수록 · 수업 미언급]`, `[강의록 수록 · 교수 참고/비중 낮음 언급]`, `[강의록 수록 · 교수 시험 제외 언급]`)와 자연스러운 설명 문장으로 구분한다. 교수의 시험 제외·비중 낮음 발언은 PART 1의 실제 발언에 근거해야 하며 초록(`professor_exam`) 형광펜을 칠하지 않는다.
- `sections`는 큰 주제 단위다. 번호가 있는 주제 제목, running header와 footer를 유지하고 큰 주제는 새 페이지에서 시작한다. 밀접한 소절은 한 section 안의 `heading`으로 묶는다. 자동 목차는 별도 납품 요구가 아니다.
- 소절 시작점을 옮길 때 작업 JSON의 해당 `blocks[]`에 `page_break_before:true`를 지정한다. 원본 파일은 변경하지 않는다. 렌더러는 새 페이지에 제목과 함께 들어가는 표를 통째로 옮기고, 한 페이지보다 긴 표만 행 단위로 나눈다.

## 교정 기록과 외부 표준 근거

검증된 오류는 본문에서 교정한다. 전사 원문과 강의 원본 파일은 변경하지 않는다. `reference_sources`에 실제로 조회한 교과서·학회 지침 등의 발췌파일을 선언하고, `corrections`에 교정 전후를 기록한다. 외부 자료 URL은 출처 기록이다. 렌더러가 URL을 자동으로 열어 내용이나 신뢰성을 확인하지는 않는다.

```json
{
  "reference_sources": [{
    "path": "references/standard-excerpt.txt",
    "title": "실제로 조회한 교과서 또는 학회 지침의 제목",
    "url": "https://example.org/replace-with-verified-source",
    "locator": "판·장·쪽 또는 문서 절"
  }],
  "corrections": [{
    "source": "transcript.md",
    "locator": "PART 2 해당 소제목",
    "before": "원문에 실제로 존재하는 교정 대상 구절",
    "after": "검증한 근거에 맞춘 학습 설명",
    "reason": "강의 맥락과 표준 근거가 교정을 뒷받침하는 이유",
    "grounding": [{
      "source": "references/standard-excerpt.txt",
      "quote": "실제로 조회한 자료에서 발췌파일에 저장한 정확한 인용",
      "locator": "판·장·쪽 또는 문서 절"
    }]
  }]
}
```

이 예시의 제목·URL·인용은 자리표시자다. 실제 작업에서는 확인한 출처로 모두 바꾼다. `reference_sources`의 `path`, `title`, `url`, `locator`는 필수다. `corrections`의 `source`, `locator`, `before`, `after`, `reason`, `grounding`도 필수다. `before`는 `transcript` 또는 `lecture` 파일에 실제로 있어야 한다. `grounding`은 `transcript`, `lecture`, 선언한 `reference_sources`를 사용할 수 있다.

강의의 정확한 표기로 해소되는 전사 오기는 대응 강의를 근거로 교정할 수 있다. 의학적 주장 충돌은 검증한 표준 근거를 함께 사용한다. 인용이 실제 파일에 존재하는지와 교정의 의학적 타당성은 다른 검사다. 자료의 적용 시점·대상·조건을 확인하고, 교정한 설명이 실제 본문·요약에 반영됐는지 의미 검토한다. 환자별 수치·누락 정보, 교수 발언이나 시험 예측을 새로 만들지 않는다.

교정 전후·원본 충돌·제작상 불확실성 메모는 작업 JSON에 남긴다. 학습 본문에는 정확한 설명을 쓰고 실제 임상적 조건·예외·지식의 한계를 설명한다. 근거가 부족해 핵심 결론을 정하지 못하면 채팅에 보고하며 임의의 결론으로 완료하지 않는다.

## 요약과 색 표시의 근거

`grounding`과 `evidence`의 `quote`는 지정 파일에 실제 존재해야 한다. 키워드·핵심 정리는 `transcript`의 PT2, `lecture`, 선언한 `reference_sources`를 근거로 쓴다. 교정된 요약은 교정에 사용한 근거에 연결한다. 근거 인용·위치는 작업 JSON에 남으며 납품 PDF/DOCX에 개인 파일 경로나 제작 로그를 출력하지 않는다.

노랑 `FFF8D9`은 `kind:question`이며 `source`가 `question_sources`에 포함되어야 한다. 초록 `E7F3E7`은 `kind:professor_exam`, `explicit:true`이며 `source`가 `transcript`여야 하고 인용은 PART 1에 있어야 한다. 교수 발언 형식 예시는 `{"kind":"professor_exam","source":"transcript.md","quote":"이 비교는 시험에 출제합니다.","locator":"PART 1 비교 설명","explicit":true,"match_reason":"교수가 같은 비교를 시험 대상으로 직접 지목했다."}`다. 실제 발언이 없는 자료에 예시를 복사하지 않는다.

두 근거가 겹치면 같은 run의 `evidence` 목록에 넣는다. 본문 노랑과 인접 초록 표지로 둘을 보존한다. 기계 검사는 실제 인용 존재·파일 종류·명시 플래그를 확인한다. 표시한 내용과 인용의 의미가 맞는지, 부정·제외 발언인지, 실제 교수 발언인지는 원문 문맥으로 검토한다. `match_reason` 작성만으로 검토가 끝나지 않는다.

## 같은 실제 야마 문항집의 PDF 병합

병합 helper에는 `pypdf`와 `PyMuPDF`가 필요하다.

병합할 강의의 소속을 먼저 검토한다. 제목·과목 유사성만으로 다른 교수나 다른 야마를 합치지 않는다. `yama`에 실제 문항집 파일을 지정하고, `grouping_basis`에 그 문항집의 ID·범위·강의 소속을 확인한 근거를 적는다. 경로는 병합 manifest 위치를 기준으로 해석한다. 다음 예시의 경로와 근거는 실제 확인한 값으로 바꾼다.

```json
{
  "originals": ["lecture-1.pdf", "lecture-2.pdf"],
  "groups": [{
    "group_id": "clinical-chemistry",
    "yama": "questions/clinical-chemistry.docx",
    "grouping_basis": "이 문항집의 실제 범위와 강의 소속을 확인한 근거",
    "output": "final/임상화학_PT2_정리본.pdf",
    "lectures": [
      {"title": "임상화학 1", "pdf": "lecture-pdfs/임상화학1.pdf"},
      {"title": "임상화학 2", "pdf": "lecture-pdfs/임상화학2.pdf"}
    ]
  }]
}
```

```powershell
python scripts/merge_studies.py "<작업폴더>/merge.json" --work-dir "<작업폴더>/merge-qa"
```

`groups`와 `lectures`의 배열 순서를 보존한다. 강의 순서는 사용자 지정 또는 확인한 강의 순서로 작성한다. 단일 강의 그룹도 허용한다. 기존 합본이나 같은 작업 폴더의 `qc.json`이 있으면 재실행에 `--overwrite`가 필요하다. 사용자 요청에 따른 수정에만 이 옵션을 쓰거나 새 작업 폴더를 사용한다. 모든 그룹 검증을 마친 뒤 최종 합본을 저장하므로 검증 실패 시 기존 합본을 보존한다.

병합은 PDF에만 적용하며 강의별 편집 가능한 DOCX는 유지한다. 실제 같은 야마에 속하는지 판단하는 일은 에이전트의 근거 검토가 담당한다. 병합 스크립트 실행 성공만으로 소속 근거가 검증되지는 않는다. 작업 폴더의 `merge-<uuid>/group-NNN-pages/page-NNNN.png`와 `qc.json`을 최종 합본 검수에 사용한다.

## 검사와 실패

`originals`에는 참조한 원본 PDF/PPTX 등을 모두 지정한다. 입력 JSON·전사·강의·기출·표준 근거 발췌·그림·원본과 겹치는 출력이나, 이 파일들을 포함하는 작업 폴더는 `--overwrite`와 관계없이 거부한다. 소스가 보호된 위치에 있더라도 원본 파일을 직접 편집하지 않는다.

렌더러는 실행마다 작업 폴더에 `run-<uuid>`를 만든다. 그 안에 `study.html`, `study.pdf`, `study.docx`, `layout.json`, PDF 전 페이지 PNG를 보존한다. `--converter`를 지정하면 `docx-qa/docx-render.pdf`와 그 전 페이지 PNG도 만든다. 두 새 산출물의 자동 검사가 끝난 뒤 납품 경로에 저장한다. 작업 폴더의 `qc.json`은 사용한 `run_dir`, 최종 파일 SHA-256, `docx_conversion`, 선택형 `docx_qa`를 기록한다.

`layout_warnings`의 `sparse continuation`은 같은 주제의 연속 페이지에 내용이 적다는 뜻이다. 실제 페이지를 확인하고 소절의 `page_break_before`를 조정해 배치를 고친다. 경고를 없애려고 학습 내용을 삭제하거나 줄이지 않는다. `docx_conversion.method`는 `pdf2docx` 또는 `reviewed-json-native-recovery`이며, `pdf_to_docx_attempt`에 실제 시도와 품질 검사 결과를 남긴다.

빈 페이지, 페이지 경계, 실제 PDF 폰트 등의 자동 검사 결과와 내용·시각 검수 결과를 구분한다. `visual_review`, `semantic_review`, `docx_render_review`는 실제 확인 전 `pending`으로 유지한다. `font-checks.json`은 Chromium에서 실제 사용한 글리프와 글꼴을 확인하는 내부 QA 근거다. 동봉 글꼴의 cmap에 없는 특수문자만 실제 글리프 근거를 확인해 개별 대체 글꼴을 허용한다. 한글·Latin 문자·숫자의 글꼴 대체는 허용하지 않는다.

최종 PDF의 전 페이지와 DOCX의 별도 QA PDF 전 페이지를 읽고, 글자 누락·폰트 대체·표와 그림의 잘림·겹침·제목 고립·하단 잔여 줄을 고친다. PDF→DOCX가 정상 종료되어도 편집 가능성과 내용·색 표시가 보존됐는지 직접 확인한다.

병합의 `qc.json`에서는 강의별 시작 페이지, bookmark, 페이지 수, 텍스트·페이지 크기·렌더 결과와 입력 전후 SHA-256을 확인한다. 합본도 전 페이지를 검수한다. 자동 검사만으로 의학적 정확성·인용 타당성·학습 내용 누락을 보증하지 않는다. 최종 PDF/DOCX SHA-256에 연결해 실제 확인한 페이지와 의미 검토 결과를 기록한다.

기존 출력 파일을 새 변환 성공의 증거로 사용하지 않는다. PDF 또는 DOCX만 있거나 Word 재출력을 확인하지 못한 경우 완료한 형식과 남은 검수를 정확히 보고한다. 모든 형식의 검수가 끝나기 전 두 형식 완료를 주장하지 않는다.
