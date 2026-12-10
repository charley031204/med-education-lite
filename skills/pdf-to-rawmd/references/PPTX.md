# PPTX 직접 처리

슬라이드 순서는 ZIP 내부 파일명 순서가 아니라 presentation 관계 순서다. `.ppt`는 이 도구의 입력이 아니다. PowerPoint/LibreOffice로 별도 `.pptx` 사본을 만들거나 PDF 경로를 사용하고 원본은 보존한다.

## 추출

`python-pptx`가 있는 Python에서 실행한다. 코드 전문을 컨텍스트에 올릴 필요는 없다.

기본은 [SOURCE_MAP.md](SOURCE_MAP.md)의 전체 inventory를 최종 위치에 한 번 만들고, 각 새 작업자가 담당 `views/page_NNN.txt`만 읽는 흐름이다. 원래 native TXT/JSON은 bundle의 `evidence/pptx/`에도 보관된다. 전체 source-map이 이미 있으면 작업자마다 전체 inventory를 다시 만들지 않는다.

```text
python scripts/extract_pptx.py INPUT.pptx --out JOB/native --slides 1-15
```

별도 native 추출이 필요하면 Subagent는 `--slides`에 배정받은 최대 15슬라이드만 지정한다. 추출 도구 자체는 범위 생략 시 전체를 디스크에 저장할 수 있지만, 이를 한 작업자가 전부 읽는 용도로 사용하지 않는다. `--out`은 새 폴더여야 한다. 콘솔에는 요약만, 폴더에는 `manifest.json`, **`slide_NNN.txt`**, 상세 `slide_NNN.json`, `media/`와 `.[원본파일명]_source-map/`이 생긴다. 자동 생성 source-map은 native TXT의 선택 범위와 별개로 원본 전체 inventory다. 최종 근거로 사용할 source-map은 영구 출력 위치에 남기며 임시 폴더 정리로 없애지 않는다.

**읽기 시작점은 담당 범위의 TXT다.** source-map 투영은 source ID를, native `slide_NNN.txt`는 원래 shape ID를 사용한다. 원문 텍스트·표 셀·이미지 경로와 객체 ID를 읽고 렌더를 대조한다. JSON에는 정확한 추출 근거를 남기지만 파일 전체를 모델에 읽히지 않는다. 필요한 원래 shape 객체와 필드만 다음처럼 로컬 도구가 골라 출력하게 한다. bundle 근거를 조회할 때는 `JOB/native/` 대신 `BUNDLE/evidence/pptx/`를 사용한다.

```text
python scripts/extract_pptx.py --inspect JOB/native/slide_006.json --shape 4 --field image
python scripts/extract_pptx.py --inspect JOB/native/slide_006.json --shape 4 --field geometry
python scripts/extract_pptx.py --inspect JOB/native/slide_006.json --shape 2 --field style
```

ID는 해당 TXT의 `object` 표기를 사용한다(예시는 실제 ID가 아니다). 객체 필드는 `style`, `geometry`, `image`, `table`; 슬라이드 필드 `review`, `inherited`, `notes`는 `--shape` 없이 조회한다. 그룹 자식 ID는 `5/6`처럼 경로를 유지한다. 누락된 서식/관계는 원본 OOXML에서 해당 부분만 조회할 수 있다. Main은 TXT·JSON·렌더를 읽지 않는다.

- TXT/JSON은 문서 작성의 근거이며 완성 RAW MD가 아니다. 객체의 순서는 z-order이므로 위치·그룹·화면을 근거로 실제 읽기 순서를 정한다. TXT는 서식 없는 전사 근거다. 강조·목록 계층·표 병합을 버리지 말고 렌더와 필요한 상세 필드를 대조한다.
- 텍스트에는 paragraph level, runs, 명시적 bold/italic/위첨자·아래첨자, bullet 속성이 담긴다. `null`은 서식 없음이 아니라 상속이다. 테마·마스터·레이아웃의 스타일과 자동 번호를 화면/OOXML로 보완한다. 원문 개행, 공백, 기호, 강조를 임의로 합치지 않는다.
- 표에는 병합 origin/span과 covered cell이 담긴다. STANDARD §5대로 병합 값을 풀고 주석을 남긴다. 표 스크린샷은 텍스트 표의 대체가 아니다.
- 이미지 blob은 원본 바이트다. crop/rotation/flip·투명 효과·중첩을 적용한 최종 표시 모습과 다를 수 있다. 단독 사진이고 표시가 동일하면 사용하고, 최종 임베드는 PNG로 저장한다. 복합 그림은 렌더 크롭을 사용한다.
- 그룹 자식 좌표는 그룹 내부 좌표다. 전체 슬라이드 좌표로 간주해 바로 크롭하지 않는다. 중첩 그룹·변환은 렌더나 좌표 변환을 사용한다.
- chart/SmartArt/OLE/수식/미디어/외부 연결/상속된 내용 등은 `review_reasons`로 표시한다. 이 목록은 완전성 인증이 아니다. 지원되지 않은 객체를 버리지 말고 OOXML·원본 렌더 등으로 복원한다. SmartArt의 텍스트만 추출해 관계를 추정하지 않는다.
- 발표자 노트는 `speaker_notes`로 별도 보관하고 슬라이드 본문에 섞지 않는다. 요청 범위에 노트가 포함되면 별도 부록/파일로 제공한다. 기본은 보이는 슬라이드 내용이며 숨김 슬라이드도 원본 번호에 포함한다.
- `manifest.json`의 source hash와 슬라이드 총수로 입력·범위를 확인한다. 배경·마스터·레이아웃 관계는 별도로 남기므로 실제로 표시되는 학습 내용이 없는지 대표 렌더와 대조한다. 숨겨진 대체 XML과 보이는 본문을 중복 전사하지 않는다.

## 영구 source-map 연결

[SOURCE_MAP.md](SOURCE_MAP.md)의 `mededu-source-map/1`로 전체 원본 inventory를 영구 저장한다. 기존 `extract_pptx.py`의 TXT/JSON은 native 근거이며 최종 RAW MD와의 연결은 별도의 `links.json`에 기록한다. 작업자는 담당 범위의 텍스트 투영에서 source ID를 확인하고 `chunk_NN.map.json`으로 RAW 블록에 연결한다. 기존 shape 경로 ID와 source-map ID를 문구나 순서로 임의 치환하지 않는다.

PPTX의 원래 `box_emu`와 그룹 경로·변환 근거를 보존한다. `1 pt = 12700 EMU`지만 이 단위 환산만으로 그룹 자식의 슬라이드 좌표가 되지는 않는다. 중첩 그룹 변환·rotation/flip이 합성됐는지 확인하고 미합성 좌표는 `geometry_status=unavailable`로 남긴다. 렌더에서 실제 위치를 확인하기 전 후속 객체의 배치 근거로 사용하지 않는다. 실제 페이지 좌표를 확인·보완한 방법과 상태를 source-map에 저장한다.

표 셀·문자별 좌표, chart/SmartArt·상속 내용 등의 근거가 없거나 미지원이면 해당 상태를 남긴다. 객체 inventory 저장을 모든 표시 내용의 인식·복원 완료로 보고하지 않는다. 최종 source-map·RAW MD·참조 이미지는 임시 추출 폴더의 정리 대상에서 제외한다.

## 렌더와 이미지

Windows PowerPoint가 있으면 필요한 슬라이드만 직접 PNG로 내보낼 수 있다(PDF 불필요).

```text
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/render_slides.ps1 -InputPath INPUT.pptx -OutputDir JOB/render -Slides "6,14,15"
```

PowerPoint를 read-only·창 없이 열고 저장하지 않는다. `-Slides` 생략 시 전체를 렌더한다. 기본 폭은 1600px이며 `-Width`로 조절한다. 다른 OS에서는 사용 가능한 PPTX renderer 또는 LibreOffice의 별도 PDF 사본을 써도 된다. 렌더 실패·폰트 대체가 있으면 누락 없이 처리됐다고 주장하지 않는다.

렌더의 비율과 manifest의 슬라이드 크기로 크롭 좌표를 환산한다. 관련 라벨·화살표를 함께 넣되 본문/문항 전체를 그림으로 대체하지 않는다. 그림 자체의 정보와 STANDARD §7 묘사를 함께 보존한다. 영상·애니메이션의 동적 내용은 정지 화면만으로 검증할 수 없으므로 해당 슬라이드와 한계를 보고한다.
