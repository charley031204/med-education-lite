# SOURCE_MAP — 영구 원본 근거와 RAW 연결

`mededu-source-map/1`의 단일 기준이다. `pdf-to-rawmd`가 저장하고 후속 필기·Goodnotes 작업이 소비한다. 보이는 RAW 제목·본문·표·수식·Figure 양식은 [RAW_MD_STANDARD.md](RAW_MD_STANDARD.md)를 유지한다.

## 1. 최종 산출물과 역할

매 변환에서 원본 전체 페이지의 native inventory를 코드로 추출한다. 사용자 지정 RAW 범위와 inventory 범위를 구분한다. RAW만 요청해도 아래 폴더를 최종 MD와 함께 남긴다.

```text
강의_rawmd.md
.강의_source-map/
  manifest.json
  pages/page_001.json
  views/page_001.txt
  evidence/...
  media/<sha256>.<ext>
  links.json
동봉 이미지/<기존 Figure 규격 PNG>
```

- `manifest.json`: 원본 hash·실제 페이지 수·추출기·좌표 체계·페이지/근거 파일 hash·상태.
- `pages/`: 페이지 geometry, 객체 ID, native/OCR/시각 판독·표 근거와 가용성.
- `views/`: source ID를 붙인 텍스트 중심 투영. 상세 좌표·문자 배열·벡터 path를 반복하지 않는다.
- `evidence/`·`media/`: native 상세, OCR/시각 전사 입력·결과, 원본 이미지 등 재검증 근거. native bytes와 최종 표시 crop을 구분한다.
- `links.json`: 최종 RAW MD의 hash, 숨은 블록 ID, 정확한 UTF-8 byte range와 source IDs.

새 source-map 폴더는 RAW MD와 같은 폴더에 `.[원본파일명]_source-map/`으로 만든다. 점 접두사를 숨기는 뷰어는 이 폴더를 기본 목록에 표시하지 않는다. 기존 번들은 점 접두사 유무와 관계없이 실제 경로로 열 수 있다. 이 폴더·최종 MD·RAW에서 참조하는 이미지는 임시 파일 정리 대상이 아니다. 기존 폴더와 충돌하면 점 접두사를 유지한 새 출력명을 쓴다. 원본 `path_hint`는 위치 힌트이며 원본의 동일성은 SHA-256으로 확인한다. source-map은 원본 파일 자체를 대신하지 않는다.

Main은 source-map의 요약·경로·수치·문제 번호만 받는다. 전체 JSON, 텍스트 투영, 최종 본문, OCR 결과, 페이지/크롭 이미지는 Main에 출력하지 않는다. 변환·독립 검토 작업자는 각각 새 컨텍스트로 최대 15페이지를 받아 해당 범위의 투영과 필요한 객체 필드만 읽는다.

## 2. 도구 경계

`scripts/source_map.py`를 Python으로 실행한다. 입력·출력 경로는 실제 절대 경로로 전달한다. 아래 `INPUT`, `BUNDLE`, `RAW_MD`, `CHUNK_MAP`은 경로 자리표시자다. 새 변환에서는 `BUNDLE`에 `.[원본파일명]_source-map`으로 끝나는 경로를 지정한다.

```text
python scripts/source_map.py extract INPUT --out BUNDLE
python scripts/source_map.py summary BUNDLE
python scripts/source_map.py packet BUNDLE --pages 1-15
python scripts/source_map.py inspect BUNDLE --page 1 --object SOURCE_ID --field geometry
python scripts/source_map.py import-recognition BUNDLE --input RECOGNITION_JSON
python scripts/source_map.py link BUNDLE --raw-md RAW_MD --chunk-map CHUNK_MAP
python scripts/source_map.py validate BUNDLE --raw-md RAW_MD --summary
```

`--chunk-map`은 반복할 수 있다. `packet`은 1–15페이지의 텍스트/ID 투영으로 제한하며 배정받은 작업자만 읽는다. `SOURCE_ID`는 투영에 표시된 실제 ID다. `inspect`의 객체 필드는 `geometry|text|style|native|image|table|relationships`이고 지정한 객체·필드만 반환한다. 좌표가 필요하면 `geometry`, 글꼴/강조가 필요하면 `style`, 이미지 배치가 필요하면 `image`를 조회한다. 객체에 해당 필드가 없으면 실패하며 다른 필드 전체를 대신 출력하지 않는다. 이 도구에는 전체 JSON을 stdout으로 덤프하는 모드가 없다. extract/summary/link/validate/import-recognition은 UTF-8 요약만 반환한다.

PDF의 기본 투영은 text-block ID를 보여준다. span의 강조/글꼴이 필요하면 block의 `relationships`에서 `child_ids`를 골라 line→span으로 좁힌 다음 해당 span의 `style`을 조회한다. `relationships`는 어떤 객체에서도 `parent_id`, `child_ids`, 원래 `relations`를 반환하며 본문을 포함하지 않는다. 전체 페이지 JSON을 읽어 자식 ID를 찾지 않는다.

공용 Python 진입점:

```python
extract_source_map(source, out_dir)
inspect_source_map(map_dir, page, object_id, field)
link_raw(map_dir, raw_md, chunk_maps)
register_crop(map_dir, page, object_ids, bbox_pt, png_path)
import_recognition(map_dir, recognition_json)
validate_source_map(map_dir, raw_md=None)
```

## 3. Manifest와 영구 파일

Manifest의 핵심 필드는 다음과 같다. `pages`, `artifacts`는 실제 저장한 전체 목록이며 아래는 한 페이지 예시다.

```json
{
  "schema": "mededu-source-map/1",
  "source": {"path_hint": "...", "sha256": "...", "format": "pdf", "page_count": 1},
  "extractor": {"name": "...", "version": "..."},
  "coordinate_system": {"unit": "pt", "origin": "top-left", "space": "unrotated-page"},
  "inventory_pages": [1],
  "raw_pages": [1],
  "pages": [{"number": 1, "detail_path": "pages/page_001.json", "text_view_path": "views/page_001.txt", "sha256": "...", "text_view_sha256": "...", "object_count": 1}],
  "artifacts": [{"path": "evidence/...", "sha256": "...", "role": "native"}],
  "links_sha256": "...",
  "status": {"inventory": "complete", "mapping": "pending", "recognition": "unreviewed"}
}
```

`inventory_pages`는 실제 원본 문서의 전체 페이지이고 `raw_pages`는 최종 MD에 결합한 원본 페이지다.

`status.inventory=complete`는 지원되는 native inventory가 저장됐다는 뜻이다. 이미지 내부 글자의 OCR, 표/도식의 의미 인식, 시각 복원, RAW 연결이 모두 완료됐다는 뜻이 아니다. 이 결과들은 페이지·객체별 상태와 독립 검수 결과로 따로 확인한다. 저장 가능한 근거가 없으면 원인과 해당 페이지/객체를 남긴다.

## 4. 좌표와 객체 ID

PDF evidence의 기준은 **회전 전 보이는 CropBox의 좌상단을 원점으로 하는 pt**다. `bbox_pt=[x0,y0,x1,y1]`은 x/y/width/height가 아니다. 1pt는 1/72인치이며 x는 오른쪽, y는 아래로 증가한다.

`quads_pt`는 quad 목록이며 각 quad는 `UL,UR,LL,LR` 순서의 좌표 8개 `[ul_x,ul_y,ur_x,ur_y,ll_x,ll_y,lr_x,lr_y]`다. bbox의 축 정렬 모양과 혼동하지 않는다. 제공되지 않은 quad는 `null`이다.

페이지 `geometry`는 `media_box_pt`, `crop_box_pt`, `rotation_degrees`, `size_pt`, `display_size_pt`, `native_to_unrotated`, `unrotated_to_display`를 보관한다. 원본 박스의 오프셋과 회전을 버리지 않는다. Affine `[a,b,c,d,e,f]`는 아래 식이다.

```text
x' = a*x + c*y + e
y' = b*x + d*y + f
```

후속 Goodnotes plan은 `display-page` pt를 사용한다. source bbox/quad/points를 `unrotated_to_display`로 변환하며 회전된 bbox는 네 모서리를 모두 변환해 계산한다. 원본 회전 전 bbox를 그대로 화면 좌표로 사용하지 않는다. OCR/크롭의 pixel 좌표는 입력 region·pixel 크기와 pixel→page 변환 근거로 환산한다.

PPTX는 `box_emu` 등 원시 근거를 함께 저장한다. `1pt=12700EMU`다. 그룹 자식 좌표는 그룹 로컬 좌표이며 단위 환산만으로 슬라이드 좌표가 되지 않는다. 부모의 `off/ext/chOff/chExt`, rotation/flip과 중첩 경로를 보존한다. 전체 변환이 합성되지 않은 객체는 `geometry_status=unavailable`로 남긴다. 사용할 실제 영역을 원본 렌더/OOXML로 확인하고 그 방법·검토 상태를 기록한다. 렌더 영역은 원래 native geometry를 덮어쓰지 않고 실제 source IDs를 연결한 `register_crop`의 derived object로 저장할 수 있다. 이 API는 네이티브 그룹 변환이나 개별 글자 좌표를 자동 합성하지 않는다. 제공되지 않은 문자·표 셀 좌표를 추정치로 확정하지 않는다.

객체 ID는 `p001:text-block:<digest>`처럼 bundle 안에서 고유하다. 원본 SHA-256·페이지·native locator·추출기 version으로 deterministic하게 부여한다. 원본이나 추출기가 바뀐 다른 bundle의 ID를 재사용하지 않는다. `native_locator`는 원본에서의 객체 경로/추출 위치이고 `parent_id`는 계층, `z_order`는 표시 순서 근거다. 읽기 순서는 작업자가 원본으로 판단한다.

객체 공통 필드:

| 필드 | 의미 |
|---|---|
| `id`, `kind`, `native_locator` | 객체 식별과 원본 근거 위치 |
| `parent_id`, `z_order` | 그룹/텍스트 계층과 표시 순서 |
| `bbox_pt`, `quads_pt`, `geometry_status` | 기준 좌표와 실제 가용성 |
| `text`, `style` | 추출 문자열·강조·글꼴 근거 |
| `image`, `path_data` | 이미지 배치·벡터의 native 표시 근거 |
| `evidence_refs`, `relations` | 상세 근거 파일·관련 객체 IDs |
| `recognition` | native/OCR/시각 판독 방법·confidence 가용성·검토 상태 |

PDF text의 block/line/span/word/char 근거와 제공되는 bbox/quad를 디스크에 남긴다. 문자별 상세를 기본 투영에 반복하지 않는다. PDF 이미지 자산은 hash로 중복 제거하되 **같은 xref/자산이 여러 위치에 표시되면 배치마다 별도 객체 ID**를 만든다. 각 배치의 transform·xref, 자산/마스크와 clip 가용성을 저장한다. 추출기가 clip을 제공하지 않으면 `clip_status=not_provided`다. 벡터는 지원되는 path primitive·stroke/fill·opacity·clip/z-order를 저장하며 bbox만으로 완전 복원됐다고 판정하지 않는다. PDF annotations/widgets/links도 native inventory에 포함한다.

## 5. OCR·표·관계의 인식 상태

Native 추출과 인식은 별개다. 스캔 이미지 객체가 저장됐다고 내부 텍스트·표·도식이 인식된 것은 아니다. 이미지 내부 라벨·스캔·native 추출 실패 영역은 OCR 또는 시각 전사로 보완하고 원래 결과와 검토 근거를 디스크에 남긴다. Native text가 있는 페이지에서도 raster 라벨을 실제로 확인한다.

인식 근거에는 `recognition.method`, 엔진/입력 region, 입력 pixel geometry와 변환, 원래 문자열, confidence와 가용성, 검토 상태를 남긴다. 엔진이 confidence를 제공하지 않으면 `null`이며 `confidence_status=not_provided`다. 시각 판독의 자신감을 OCR 엔진 수치로 발명하지 않는다. 원래 OCR 결과와 수정·검토 결과를 구분하고, 미해결·부분·미검증 상태를 완전 인식으로 보고하지 않는다. 모든 raster 페이지/객체가 자동 인식됐다는 보장은 없다.

OCR 또는 시각 전사 작업자는 최대 15페이지의 다음 JSON을 저장하고 `import-recognition`으로 등록한다. 아래 문자열·좌표는 형식 예시이며 실제 source hash·원본 region·판독 결과를 기록한다. `native_locator`는 같은 인식 작업 안에서 고유한 위치다.

```json
{
  "schema": "mededu-source-recognition/1",
  "source_sha256": "...",
  "pages": [{
    "page": 1,
    "engine": "사용한 OCR 엔진",
    "method": "ocr",
    "input": {"bbox_pt": [0, 0, 300, 500], "pixel_to_unrotated": [0.5, 0, 0, 0.5, 0, 0], "dpi": 144, "render_size_px": [600, 1000]},
    "objects": [{"native_locator": "word/0", "text": "판독한 원문", "bbox_pt": [10, 20, 40, 30], "quads_pt": null, "confidence": null, "status": "pending_review"}]
  }]
}
```

시각 전사라면 실제 method와 engine을 `visual-transcription` 등으로 기록하고 confidence를 `null`로 남긴다. Importer는 인식 JSON을 `evidence/`에 복사하고 `recognized-text` 객체를 추가한다. pixel→unrotated 행렬을 필수로 검사한다. 등록 결과는 `imported_pending_review`, 페이지 coverage는 `recognition_imported_pending_review`이며 단순 import로 검토 완료 처리하지 않는다. 원본·native 객체는 변경하지 않는다.

PDF 표는 native semantic table이 아닐 수 있다. 자동 검출기의 방법·가용성, 셀 geometry·행열 수·텍스트·header 원결과를 보관한다. 검출은 `detected_unverified`이며 실패/미지원/미검출 상태도 페이지 coverage에 남긴다. 병합·셀과 native text IDs의 대응은 원본 화면을 대조해 확인하며 자동 검출만으로 확정하지 않는다. 미지원/미검증 표는 native 텍스트·벡터·원본 화면으로 복원하고 수동 확인 상태를 검토 결과에 남긴다. PPTX 표의 native 셀/병합 정보도 원본 화면과 대조한다. 도식의 관계는 원본 화살표·연결선·범례에 근거해 검토하며 인식되지 않은 관계를 ID 연결로 추정하지 않는다.

## 6. RAW의 명시적 많대많 연결

작업자는 source ID가 표시된 담당 페이지 투영을 읽고 논리 RAW 블록에 paired anchor를 넣는다. 페이지 마커는 anchor 밖에 두고 표 셀 내부에는 넣지 않는다. 하나의 Figure 묘사와 실제 임베드를 한 블록으로 연결할 수 있다.

```markdown
<!-- page 1 -->
<!-- raw:block p001-b001 -->
## 원본의 실제 제목
<!-- /raw:block p001-b001 -->
```

동일 chunk의 `chunk_NN.map.json`:

```json
{
  "schema": "mededu-source-map-chunk/1",
  "source_sha256": "...",
  "chunk_md_path": "chunk_01.md",
  "chunk_md_sha256": "...",
  "blocks": [{"id": "p001-b001", "page": 1, "source_ids": ["실제 source ID"], "relation": "transcription", "status": "verified"}]
}
```

한 RAW 블록에 여러 source IDs를 연결하고 같은 source ID를 여러 RAW 블록에서 참조할 수 있다. 여러 native spans를 합친 문장, 텍스트/벡터/이미지로 구성된 Figure, 병합 셀을 풀어 쓴 표를 이 방식으로 연결한다. 제목·표·그림을 ID 개수에 맞추려고 나누거나 줄이지 않는다.

`verified`는 작업자가 원본·완성 블록·해당 source IDs를 실제 대조한 상태다. 문자열 유사도·추출 순서·page 번호만으로 verified를 만들지 않는다. 매핑이 없으면 `source_ids=[]`, `status=missing|unmapped|unverified`와 비어 있지 않은 `reason`을 기록한다. 이 경우 ledger는 남지만 전체 mapping은 `pending_review`이며 unresolved warning을 보고한다. `verified`와 빈 IDs 조합은 실패다. 부분/미확인 연결도 해당 상태와 이유를 남긴다. 없는 객체 ID를 발명하지 않는다.

Main은 chunk를 로컬 코드로 원본 순서에 맞춰 결합하고 `link_raw`로 최종 `links.json`을 만든다.

```json
{
  "schema": "mededu-raw-links/1",
  "raw_md_path": "...",
  "raw_md_sha256": "...",
  "entries": [{"anchor": "p001-b001", "page": 1, "source_ids": ["실제 source ID"], "byte_range": [100, 140], "content_sha256": "...", "relation": "transcription", "status": "verified"}]
}
```

Byte range는 **실제로 저장된 UTF-8 bytes**의 `[start,end)`이며 anchor를 제외한 본문을 가리킨다. 글자 offset·줄 번호·다른 개행으로 변환한 문자열 위치와 섞지 않는다. 정확한 범위와 content hash는 코드가 계산한다. 누락/중복 anchor, 원본 SHA 불일치, 알 수 없는 ID, 실제 page 마커와 다른 페이지 연결, anchor로 감싸지 않은 페이지 본문은 검증 실패다. 파일 헤더·페이지 마커와 블록 사이의 공백은 본문 연결 대상에서 제외한다. 미매핑/미검증 상태를 보존하며 본문 품질 검수와 따로 보고한다.

## 7. 최종 Figure crop과 수정 후 stale

승인된 최종 crop은 원본 객체와 별개의 derived object다. 구성 원본 IDs, 실제 최종 bbox, PNG hash, pixel→page transform을 기록한다. `figextract` 후보 좌표나 원본 image blob의 bbox를 최종 crop의 좌표로 대신하지 않는다.

```text
python scripts/figextract.py --pdf INPUT --workdir JOB --redo p012 --box x0,y0,x1,y1 --label a --source-map BUNDLE
```

`--box`는 회전 전 CropBox-relative `bbox_pt`다. 도구가 회전을 반영한 표시 영역을 렌더하고 최종 pixel→unrotated 행렬을 저장한다. `--source-map`은 최종 영역과 교차하는 해당 페이지의 native 객체 IDs를 구성 근거로 등록한다. bbox 교차는 의미 검증을 대신하지 않으므로 작업자는 실제 라벨·화살표·표시 내용을 대조한다. 특정 구성 IDs를 명시해야 하면 `register_crop`에 실제 해당 페이지 IDs를 직접 전달한다.

이번 실행에서 만든 같은 페이지/파일명의 crop을 다시 만들면 동일 crop record를 갱신한다. PNG bytes는 bundle의 `media/`에 hash 이름으로 보관하므로 임시 crop 폴더 정리 후에도 근거가 남는다. 다른 도구의 crop도 **원본 페이지의 표시 회전이 반영된 PNG**여야 하며 `register_crop`으로 실제 최종 값을 등록한다. 원래 이미지 blob이나 다른 방향으로 렌더한 PNG를 같은 region으로 등록하지 않는다. 이전에 완성된 MD/이미지/source-map을 교체하려면 사용자의 교체 요청 범위를 따른다. 원본 native inventory는 crop 보정으로 덮어쓰지 않는다.

원본·최종 MD·기록된 이미지/근거 파일의 hash가 달라지면 이전 연결은 `STALE`이다. stale map의 좌표를 후속 생성·수정에 재사용하지 않는다. 단순 hash 갱신이나 문구 유사도로 복구하지 않고 영향을 받는 원본 범위와 RAW/source IDs를 다시 대조해 연결·검수를 갱신한다. 정상적인 crop 갱신 후에도 영향을 받는 RAW Figure 연결과 최종 검수를 확인한다.

수동 MD 수정 후 명시적 재연결은 다음 순서다.

1. `validate`의 stale 결과를 확인하고 후속 소비를 멈춘다. Native/media 근거까지 달라졌으면 그 근거를 먼저 재추출·검증한다.
2. 새 검토 작업자가 수정 범위를 원본과 대조한다. 실제 현재 블록 bytes·anchor를 포함하는 chunk MD와 source IDs·상태/이유를 갱신하고 현재 `chunk_md_sha256`을 저장한다. 최종 MD 블록과 chunk 블록은 byte 단위로 같아야 한다.
3. 갱신된 chunk maps 전체로 `link`를 명시적으로 호출한다. 이 경로는 현재 native/media hash, chunk MD hash, 실제 페이지·anchor·본문을 검증한 뒤 이전 RAW/links hash의 stale만 무시하여 새 연결을 기록한다. 무검토 자동 relink가 아니다.
4. 현재 최종 MD로 `validate`와 독립 검수를 다시 확인한다. 일반 validate·후속 소비는 계속 stale map을 거부하며 명시적 link 호출의 재연결 동작을 대신 수행하지 않는다.

## 8. 독립 QC와 최종 보고

변환 작업자의 확인 뒤 다른 새 작업자가 최대 15페이지씩 **전 페이지 내용·모든 표·모든 학습 Figure**를 원본과 대조한다. 행/열/병합, 수식/강조, 그림의 라벨·관계·crop과 실제 임베드를 확인한다. 단순 hash·객체 수·자동 텍스트 대조는 이 검수를 대신하지 않는다. 범위가 하나뿐이어도 독립 검토자를 사용한다.

검토 결과는 source-map의 `qc/`에 대상 원본/최종 MD hash·검토 페이지·역할·검토자와 문제를 파일로 저장한다. `qc/`는 내용이 섞일 수 있는 영구 검토 근거이며 Main은 전문을 읽지 않는다. 내용 품질, geometry/인식 가용성, RAW 매핑 완료 여부를 각각 구분한다. 모든 대상 페이지의 독립 내용/표/Figure 검토, 현재 hash에 대한 연결 검사와 미해결 상태를 확인한 후에만 전체 검수 결과를 보고한다. `validate`의 `status=valid`는 기계적 무결성 검사이며 `semantic_status`·warnings와 독립 내용 QC의 완료를 대신하지 않는다. 남은 missing/partial/unverified를 성공으로 축약하지 않는다. Main은 파일을 코드로 집계해 경로·쪽수·객체/그림/표 수·검수 상태·문제 페이지/ID만 받는다. 최종 보고에 본문·OCR 발췌·상세 JSON·이미지를 반환하지 않는다.
