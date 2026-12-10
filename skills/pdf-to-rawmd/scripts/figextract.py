#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""그림 영역 후보를 잘라낸다. 채택 판단은 하지 않는다 — 그건 페이지를 본 모델의 일이다.
영역 렌더링을 쓰는 이유: 강의 도식은 벡터이거나, 한 그림이 여러 XObject로 쪼개져 있거나,
라벨이 그림 밖 페이지 텍스트로 놓여 있다. 임베드 객체를 추출하면 파편이 나온다."""
import argparse, hashlib, importlib.util, json, os, re, sys
from pathlib import Path
try:
    import fitz
except ImportError:
    sys.exit("PyMuPDF가 없다. `pip install pymupdf --break-system-packages` 후 다시 실행하라.")

MIN_SIDE, MERGE_GAP, PADDING = 40.0, 12.0, 6.0      # pt
OVERSIZE_RATIO = 0.80                                # 페이지 80% 초과 → 스캔 의심, 자동 크롭 배제
LABEL_GAP, LABEL_SLACK = 18.0, 20.0                  # 그림 밖 짧은 라벨 흡수 범위
LABELS = "abcdefghijklmnopqrstuvwxyz"

def parse_pages(spec, count):
    if not spec:
        return list(range(count))
    out = []
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
        else:
            a = b = part
        for n in range(int(a), int(b) + 1):
            if 1 <= n <= count:
                out.append(n - 1)
    return sorted(set(out))

def collect_rects(page):
    rects = []
    for info in page.get_images(full=True):
        try:
            found = page.get_image_rects(info[0])
        except Exception:
            found = []
        rects.extend(r for r in found if not r.is_empty)
    for d in page.get_drawings():
        r = d.get("rect")
        if r is not None and not fitz.Rect(r).is_empty:
            rects.append(fitz.Rect(r))
    return rects

def merge_rects(rects, gap=MERGE_GAP):
    items, changed = [fitz.Rect(r) for r in rects], True
    while changed:
        changed, merged = False, []
        while items:
            cur, keep = items.pop(), []
            for other in items:
                probe = fitz.Rect(cur.x0 - gap, cur.y0 - gap, cur.x1 + gap, cur.y1 + gap)
                if probe.intersects(other):
                    cur |= other
                    changed = True
                else:
                    keep.append(other)
            items = keep
            merged.append(cur)
        items = merged
    return items

def absorb_labels(page, rect):
    """그림 바로 밖의 짧은 텍스트(축 이름, Fig 1, (가))를 끌어온다.
    본문 한 줄을 삼키면 전사돼야 할 텍스트가 이미지에 갇히므로 필터는 보수적으로 둔다."""
    grown = fitz.Rect(rect)
    max_w = page.cropbox.width * 0.6
    span = fitz.Rect(rect.x0 - LABEL_SLACK, rect.y0 - LABEL_GAP,
                     rect.x1 + LABEL_SLACK, rect.y1 + LABEL_GAP)
    for block in page.get_text("dict").get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            lr = fitz.Rect(line["bbox"])
            if lr.is_empty or lr.width > max_w:
                continue
            if lr.x0 < rect.x0 - LABEL_SLACK or lr.x1 > rect.x1 + LABEL_SLACK:
                continue
            if lr.intersects(span):
                grown |= lr
    return grown

def detect(page):
    bounds = fitz.Rect(0, 0, page.cropbox.width, page.cropbox.height)
    area = bounds.get_area() or 1.0
    raw = [r for r in collect_rects(page) if r.width >= MIN_SIDE and r.height >= MIN_SIDE]
    out = []
    for rect in merge_rects(raw):
        if rect.width < MIN_SIDE or rect.height < MIN_SIDE:
            continue
        oversize = rect.get_area() / area > OVERSIZE_RATIO
        if not oversize:
            rect = absorb_labels(page, rect)
        pad = fitz.Rect(rect.x0 - PADDING, rect.y0 - PADDING,
                        rect.x1 + PADDING, rect.y1 + PADDING) & bounds
        if not pad.is_empty:
            out.append({"rect": pad, "oversize": oversize})
    out.sort(key=lambda c: (round(c["rect"].y0, 1), round(c["rect"].x0, 1)))
    return out

def crop(page, rect, path, dpi):
    pix = page.get_pixmap(clip=fitz.Rect(rect) * page.rotation_matrix, dpi=dpi)
    pix.save(path)
    return pix.width, pix.height

def source_hash(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()

def page_geometry(page):
    return {'size_pt': [page.cropbox.width, page.cropbox.height],
            'crop_box_pt': list(page.cropbox), 'rotation_degrees': page.rotation,
            'unrotated_to_display': list(page.rotation_matrix)}

def register_final_crop(a, number, rect, path):
    bundle = getattr(a, 'source_map', None)
    if not bundle:
        return None
    spec = importlib.util.spec_from_file_location('mededu_crop_source_map', Path(__file__).with_name('source_map.py'))
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    data = module.read_page(Path(bundle), number)
    members = [o['id'] for o in data['objects'] if o['kind'] != 'figure-crop' and o.get('bbox_pt')
               and fitz.Rect(o['bbox_pt']).intersects(rect)]
    return module.register_crop(Path(bundle), number, members, list(rect), Path(path))

def run_detect(a):
    doc = fitz.open(a.pdf)
    fig_dir = os.path.join(a.workdir, "figures")
    os.makedirs(fig_dir, exist_ok=True)
    cands, oversize_pages, geometries = [], [], []
    for idx in parse_pages(a.pages, doc.page_count):
        page, i = doc[idx], 0
        geometries.append({'page': idx + 1, **page_geometry(page)})
        for c in detect(page):
            r, pid = c["rect"], f"p{idx + 1:03d}"
            e = {"page": idx + 1,
                 "box": [round(v, 1) for v in (r.x0, r.y0, r.x1, r.y1)],
                 "oversize": c["oversize"]}
            if c["oversize"]:
                e["file"] = None
                e["note"] = "페이지 대부분을 차지한다. 스캔 페이지일 수 있으니 --redo로 영역을 지정하거나 _full 렌더를 쓰라."
                if idx + 1 not in oversize_pages:
                    oversize_pages.append(idx + 1)
            else:
                lab = LABELS[i] if i < len(LABELS) else f"z{i}"
                i += 1
                p = os.path.join(fig_dir, f"{pid}_{lab}.png")
                w, h = crop(page, r, p, a.dpi)
                e.update({"label": lab, "file": p, "px": [w, h]})
                e['image_sha256'] = source_hash(p)
            cands.append(e)
    doc.close()
    out = os.path.join(a.workdir, "figure_candidates.json")
    with open(out, "w", encoding="utf-8") as fh:
        json.dump({"pdf": a.pdf, "source_sha256": source_hash(a.pdf), "dpi": a.dpi,
                   "coordinate_system": 'unrotated-page-pt', "pages": geometries,
                   "candidates": cands}, fh, ensure_ascii=False, indent=2)
    print(json.dumps({
        "candidates_json": out,
        "cropped": sum(1 for c in cands if c.get("file")),
        "oversize_pages": oversize_pages,
        "pages_with_candidates": sorted({c["page"] for c in cands}),
        "next": "이미 읽은 페이지 렌더를 근거로 채택할 후보를 고르고, 채택한 것만 `동봉 이미지/`로 복사하라.",
    }, ensure_ascii=False, indent=2))

def run_redo(a):
    m = re.fullmatch(r"p?(\d+)", a.redo.strip(), re.I)
    if not m:
        sys.exit("--redo 형식이 잘못됐다. `p012` 또는 `12` 형태로 주라.")
    n = int(m.group(1))
    if not a.box or not re.fullmatch(r'[A-Za-z0-9_-]+', a.label):
        sys.exit('--redo requires --box and a safe --label')
    try:
        coords = [float(x) for x in a.box.split(",")]
    except ValueError:
        sys.exit("--box 형식이 잘못됐다. `x0,y0,x1,y1` 형태로 주라.")
    if len(coords) != 4:
        sys.exit("--box 는 좌표 4개다.")
    doc = fitz.open(a.pdf)
    if not 1 <= n <= doc.page_count:
        sys.exit('--redo page is outside the document')
    page = doc[n - 1]
    rect = fitz.Rect(*coords) & fitz.Rect(0, 0, page.cropbox.width, page.cropbox.height)
    if rect.is_empty:
        sys.exit("지정한 영역이 페이지 밖이다.")
    os.makedirs(os.path.join(a.workdir, "figures"), exist_ok=True)
    candidates_path = Path(a.workdir) / 'figure_candidates.json'
    sha = source_hash(a.pdf)
    if getattr(a, 'source_map', None):
        source_manifest = json.loads((Path(a.source_map) / 'manifest.json').read_text(encoding='utf-8'))
        if source_manifest['source']['sha256'] != sha:
            sys.exit('Crop PDF does not match the source-map hash')
    existing = json.loads(candidates_path.read_text(encoding='utf-8')) if candidates_path.exists() else {
        'pdf': a.pdf, 'dpi': a.dpi, 'candidates': [], 'pages': []}
    if existing.get('source_sha256') not in (None, sha):
        sys.exit('Stale figure candidate source hash')
    existing.update({'source_sha256': sha, 'coordinate_system': 'unrotated-page-pt'})
    path = os.path.join(a.workdir, "figures", f"p{n:03d}_{a.label}.png")
    w, h = crop(page, rect, path, a.dpi)
    registered = register_final_crop(a, n, rect, path)
    candidate = {'file': path, 'page': n, 'label': a.label, 'px': [w, h], 'box': list(rect),
                 'image_sha256': source_hash(path), 'oversize': False, 'status': 'approved-crop'}
    if registered:
        candidate['source_map_id'] = registered['id']
    existing['candidates'] = [c for c in existing['candidates'] if not (c['page'] == n and c.get('label') == a.label)] + [candidate]
    existing['pages'] = [p for p in existing.get('pages', []) if p['page'] != n] + [{'page': n, **page_geometry(page)}]
    candidates_path.write_text(json.dumps(existing, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    doc.close()
    print(json.dumps({"file": path, "page": n, "px": [w, h], 'box': list(rect),
                      'image_sha256': candidate['image_sha256'], 'source_map_id': candidate.get('source_map_id')}, ensure_ascii=False))

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--workdir", required=True)
    ap.add_argument("--pages", help="예: 3-12,15. 생략하면 전 페이지")
    ap.add_argument("--dpi", type=int, default=200)
    ap.add_argument("--redo", help="재크롭할 페이지. 예: p012")
    ap.add_argument("--box", help="--redo와 함께: x0,y0,x1,y1 (pt)")
    ap.add_argument("--label", default="a")
    ap.add_argument('--source-map', help='Permanent source-map bundle; --redo upserts approved crop')
    a = ap.parse_args()
    if not os.path.exists(a.pdf):
        sys.exit(f"PDF를 찾을 수 없다: {a.pdf}")
    os.makedirs(a.workdir, exist_ok=True)
    run_redo(a) if a.redo else run_detect(a)

if __name__ == "__main__":
    main()
