# 렌더러 사용법 (`render_study.py`)

`scripts/render_study.py`는 가벼운 HTML 섹션 JSON을 받아 **작업용 HTML → Chromium A4 PDF(RIDIBatang-9) → `pdf2docx` 편집 가능한 Word(`.docx`)**를 생성하고, 시각 검수용 `page-NNN.png`를 함께 저장합니다. HTML은 `--work-dir`에만 남기며 최종 출력 폴더에는 `.pdf`와 `.docx`만 납품합니다.

## 1. 실행 명령

필요 패키지: `playwright`(Chromium), `PyMuPDF`, `pdf2docx`. Chromium이 없으면 `python -m playwright install chromium --only-shell`로 설치합니다.

```powershell
# 단일 강의 PDF + DOCX 생성 및 검수용 PNG 출력
python scripts/render_study.py render "<작업폴더>/study.json" --output "<출력폴더>/<강의명>_학습정리본" --work-dir "<작업폴더>/render"

# 수정 후 덮어쓰기
python scripts/render_study.py render "<작업폴더>/study.json" --output "<출력폴더>/<강의명>_학습정리본" --work-dir "<작업폴더>/render" --overwrite

# 같은 야마 문항집의 여러 강의 PDF 병합 (책갈피 포함)
python scripts/render_study.py merge --out "<출력폴더>/<과목>_합본.pdf" "1강 제목=lec1.pdf" "2강 제목=lec2.pdf"
```

## 2. 입력 JSON 형식 (자유로운 시맨틱 HTML)

경로는 `study.json` 위치 기준 상대경로 또는 절대경로를 사용합니다. `<img src="...">`로 지정한 로컬 이미지는 자동으로 base64 내장됩니다(원격 URL 불가). `originals`에 원본 PDF 등을 적어 두면 출력 경로가 원본과 겹칠 때 자동 차단합니다.

```json
{
  "title": "자율신경계 약리학",
  "professor": "홍길동 교수",
  "date": "2026-10-12",
  "originals": ["../04. 소스/강의록.pdf"],
  "sections": [
    {
      "chapter": 0,
      "title": "핵심 요약",
      "subtitle": "키워드와 큰 흐름",
      "html": "<h4>핵심 키워드</h4><ul><li><strong>교감신경 수용체</strong> — α1, α2, β1, β2 분포와 기전</li></ul><div class='card'><h4>핵심 정리</h4><p>이 강의는 수용체별 신호전달 경로와 표적 장기 반응을 연결해 이해하는 것이 핵심입니다.</p></div><p><span class='hl-q'>[기출] 기출 대응</span> · <span class='hl-exam'>[교수 시험 언급] 명시적 시험 언급</span> · <span class='badge badge-note'>[강의록 수록 · 수업 미언급]</span></p>"
    },
    {
      "chapter": 1,
      "title": "수용체별 신호전달과 작용",
      "html": "<p>교감신경 효능제는 결합하는 수용체 아형에 따라 세포 내 2차 전령이 달라집니다.</p><ol><li><strong>α1 수용체 (Gq):</strong> PLC를 활성화해 IP3/DAG를 증가시키고 혈관 평활근을 수축시킵니다.</li><li><strong>β1 수용체 (Gs):</strong> <span class='hl-q'>cAMP를 증가시켜 심박수와 수축력을 높입니다.</span> <span class='badge badge-q'>[기출]</span></li></ol><table><thead><tr><th>수용체</th><th>신호전달 · 주요 작용</th><th>임상 포인트</th></tr></thead><tbody><tr><td><strong>α1</strong></td><td><p>Gq → IP3 / DAG 증가</p><ul><li>혈관 평활근 수축 (혈압 상승)</li><li>동공 산대근 수축 (산동)</li></ul></td><td><p><span class='hl-exam'>기립성 저혈압 주의</span> <span class='badge badge-exam'>[교수 시험 언급]</span></p><p><span class='badge badge-note'>[강의록 수록 · 수업 미언급]</span> 강의록 p.8의 전립선 평활근 이완 표 포함</p></td></tr></tbody></table><figure><img src='../01. Raw/동봉 이미지/fig_p05a.png' alt='아드레날린 수용체 신호전달'><figcaption>그림 1. 아드레날린 수용체 아형별 2차 전령 경로 (강의록 p.5)</figcaption></figure><div class='card'><h4><span class='badge badge-note'>[강의록 수록 · 교수 참고/비중 낮음 언급]</span> 수용체 탈감작 기전 (강의록 p.14)</h4><p>강의록 p.14에 수록된 내용이며, 교수님께서 수업 중 '이 파트는 참고만 하고 넘어가세요'라고 언급하셨습니다. ...</p></div>"
    }
  ]
}
```

## 3. 기본 제공 스타일 클래스 (`assets/study.css`)

- **목록:** `<ul><li>` (Bullet, 중첩 지원), `<ol><li>` (`1.`, `2.`, `3.` 번호 목록 — 페이지가 넘어가도 `start` 번호를 유지하며 자동 분할)
- **표 (`<table>`):** 셀(`<td>`) 안에서 `<p>`, `<br>`, `<ul>`, `<ol>`로 자유롭게 줄넘김 가능. 행 단위로 페이지 분할되며, 필요 시 `<table data-page-break="before">`나 `<h4 data-page-break="before">`로 소절 시작 페이지 조정 가능.
- **강조·안내 박스:** `<div class="card">`, `<div class="flow">`, `<blockquote>`, `<div class="grid-2">`
- **하이라이트·배지:**
  - 기출 대응: `<span class="hl-q">...</span>` + `<span class="badge badge-q">[기출]</span>` (`#FFF8D9`)
  - 교수 시험 언급: `<span class="hl-exam">...</span>` + `<span class="badge badge-exam">[교수 시험 언급]</span>` (`#E7F3E7`)
  - 강의록 전용 상태: `<span class="badge badge-note">[강의록 수록 · 수업 미언급]</span>`, `<span class="badge badge-note">[강의록 수록 · 교수 참고/비중 낮음 언급]</span>`, `<span class="badge badge-note">[강의록 수록 · 교수 시험 제외 언급]</span>`
- **이미지:** `<figure><img src="..."><figcaption>...</figcaption></figure>` (강의록 그림 기본 적극 삽입)
