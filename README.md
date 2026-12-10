# Med Education Lite

수업 전·후 학습 파이프라인에 필요한 **6개 Skill**만 선별해 구성한 독립 배포용 플러그인입니다. 기존 `Med-education-plugin` 및 개인 설치 Skill을 변경하지 않으며, 저장소 링크와 [파이프라인 안내](docs/pipeline.md)를 함께 전달해 사용할 수 있습니다.

## 포함된 Skill

공통 4개 Skill은 원본 [Med Education Plugin](https://github.com/charley031204/med-education-plugin) `v1.4.6`(`e25cb74`)을 그대로 동기화했고, `transcript-study-pdf`는 원본 v1.4.6을 기반으로 Lite용 설명형·강의록 통합·이미지 적극 삽입 기능을 확장했습니다. `yama-question-answer`는 한 문항 질문 전용 Lite Skill입니다.

| Skill | 출처 | 입력 → 결과 |
|---|---|---|
| `pdf-to-rawmd` | 원본 v1.4.6 동기화 | PDF/PPTX → 원문·표·수식·실제 그림 + 영구 source-map을 보존한 RAW MD |
| `yama-chapter-word` | 원본 v1.4.6 동기화 | 기출 CSV + rawmd + 교안 → `yama-print/1.4.4` 문제 전용 Word |
| `med-transcript-polish` | 원본 v1.4.6 동기화 | Whisper TXT + 강의록 → 페이지 태깅된 교정문(PART 1) 및 정리본(PART 2) |
| `transcript-study-pdf` | 원본 v1.4.6 기반 Lite 확장 | 강의록(RAW) + 녹음정제본(PART 1·2) + 기출 → 자연스러운 설명형 학습 PDF + 편집 가능한 Word(강의록 이미지 기본 적극 삽입, 강의록 전용 내용의 수업 미언급·참고/비중 낮음·시험 제외 표기, HTML 미납품, 지정 Google Drive 업로드 지원) |
| `yama-word-obsidian` | 원본 v1.4.6 동기화 | 문제 Word + 강의록·Script → 해설 Obsidian 문항집(역변환 `to-word`, 사진 Indication 포함) |
| `yama-question-answer` | Lite 전용 | 기출 한 문항 + 질문 → 강의록·Script 근거 우선 탐색 기반 단일 문항 답변 |

> 호스트에 따라 플러그인 접두사(`med-education-lite:`)가 붙어 표시될 수 있습니다. Notion 안내의 `/Med-transcript-polish`는 소문자 `med-transcript-polish`로 호출합니다.

## 설치와 사용

Claude Code에서 별도 플러그인으로 설치할 때:

```text
claude plugin install med-education-lite --marketplace charley031204/med-education-lite
```

Python 도구 의존성을 설치합니다.

```text
python -m pip install -r requirements.txt
```

`transcript-study-pdf`는 Chromium(Playwright)·Word/LibreOffice 변환을, `yama-chapter-word`·`yama-word-obsidian`의 Word 실측은 Windows Word와 `pywin32`를 사용합니다. 사용할 수 없는 외부 프로그램이나 Drive 연결은 완료로 간주하지 않고 별도로 표시합니다.

루트 `plugin.json`은 portable plugin 형식이고 `.claude-plugin/`에는 Claude 호환 카탈로그가 있습니다. 현재 릴리스 버전은 `1.1.0`입니다([CHANGELOG.md](CHANGELOG.md)).

## 검증

```text
python -m pytest -q tests
claude plugin validate .claude-plugin/plugin.json
claude plugin validate .claude-plugin/marketplace.json
```

원본 구현: [Med Education Plugin](https://github.com/charley031204/med-education-plugin). MIT License 및 동봉 폰트 라이선스를 보존합니다.
