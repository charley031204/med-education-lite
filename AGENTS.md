# Med Education Lite

- 이 저장소는 특정 학습 파이프라인에 필요한 6개 Skill만 모아 둔 독립 배포용 플러그인이다.
- 기존 `med-education-plugin` 저장소·로컬 Skill·설치된 플러그인 캐시는 별도 요청 없이 변경하지 않는다.
- 원본과 공통인 4개 Skill(`pdf-to-rawmd`, `yama-chapter-word`, `med-transcript-polish`, `yama-word-obsidian`)은 `med-education-plugin` 원본(`origin/main`)을 기준으로 동기화한다.
- `transcript-study-pdf`는 원본 v1.4.6 렌더·디자인 기반 위에 Lite용 확장(자연스러운 설명형 문체, 강의록+녹음정제본 전수 통합, 강의록 전용 내용의 수업 미언급·참고/비중 낮음·시험 제외 표기, 강의록 이미지 기본 적극 삽입)을 유지한다.
- Lite 전용 Skill인 `yama-question-answer`는 이 저장소 안에서 자체 동작하도록 참조 문서와 인덱싱 스크립트를 함께 유지한다.
- 모든 변환·검색 작업에서 원본 PDF/PPTX/기출 파일은 절대 변형하지 않는다. 렌더·크롭·인덱스·변환은 별도 작업 파일로만 생성한다.
- 릴리스 버전은 `plugin.json`, `.claude-plugin/plugin.json`, `.claude-plugin/marketplace.json` 세 곳을 일치시킨다.
- 임시 파일은 자동 삭제하지 않는다. 원본·결과물·참조 이미지·QA 근거는 보존한다.
