#!/usr/bin/env python3
"""Recognize at most 15 PDF pages headlessly; stdout contains metadata only."""
import argparse
import hashlib
import json
import math
import subprocess
import sys
from pathlib import Path

import fitz


ENGINE = 'Windows.Media.Ocr'
PS_SCRIPT = Path(__file__).with_name('windows_ocr.ps1')


def sha256(path):
    digest = hashlib.sha256()
    with Path(path).open('rb') as stream:
        for data in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(data)
    return digest.hexdigest()


def write_json(path, payload):
    Path(path).write_text(json.dumps(payload, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')


def parse_pages(spec, count):
    numbers = []
    for part in spec.split(','):
        ends = part.strip().split('-')
        if not part.strip() or len(ends) > 2:
            raise ValueError('Invalid page range')
        first, last = int(ends[0]), int(ends[-1])
        if not 1 <= first <= last <= count:
            raise ValueError('Page range is outside the source')
        numbers.extend(range(first, last + 1))
    validate_pages(numbers, count)
    return sorted(numbers)


def validate_pages(pages, count):
    if not 1 <= len(pages) <= 15:
        raise ValueError('Recognition requires 1..15 pages per fresh worker')
    if any(type(page) is not int or not 1 <= page <= count for page in pages):
        raise ValueError('Page selection is outside the source')
    if len(set(pages)) != len(pages):
        raise ValueError('Duplicate recognition pages')


def pixel_geometry(bbox_px, pixel_to_unrotated):
    if len(bbox_px) != 4 or len(pixel_to_unrotated) != 6:
        raise ValueError('Expected four bounding coordinates and a six-value affine')
    values = [float(v) for v in (*bbox_px, *pixel_to_unrotated)]
    if not all(math.isfinite(value) for value in values):
        raise ValueError('Geometry must be finite')
    x0, y0, x1, y1, a, b, c, d, e, f = values
    if x1 < x0 or y1 < y0 or abs(a * d - b * c) < 1e-12:
        raise ValueError('Invalid pixel geometry')
    points = [(a * x + c * y + e, b * x + d * y + f)
              for x, y in ((x0, y0), (x1, y0), (x0, y1), (x1, y1))]
    return {'bbox_pt': [min(x for x, _ in points), min(y for _, y in points),
                        max(x for x, _ in points), max(y for _, y in points)],
            'quads_pt': [[value for point in points for value in point]]}


def render_page_input(page, png_path, dpi=216, max_image_edge=2400):
    if not math.isfinite(dpi) or dpi <= 0 or max_image_edge < 2:
        raise ValueError('Require positive DPI and maximum image edge >= 2')
    longest = max(page.rect.width, page.rect.height)
    # Pixmap dimensions round outward; leave one pixel when reducing resolution.
    scale = min(dpi / 72, (max_image_edge - 1) / longest)
    pixmap = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    if max(pixmap.width, pixmap.height) > max_image_edge:
        raise ValueError('Rendered image exceeds the configured OCR dimension limit')
    pixmap.save(png_path)
    affine = fitz.Matrix(1 / scale, 0, 0, 1 / scale,
                         pixmap.x / scale, pixmap.y / scale) * page.derotation_matrix
    return {'bbox_pt': [0, 0, page.cropbox.width, page.cropbox.height],
            'pixel_to_unrotated': list(affine), 'dpi': scale * 72, 'requested_dpi': dpi,
            'render_size_px': [pixmap.width, pixmap.height],
            'rotation_degrees': page.rotation}


def windows_engine_info(language):
    if sys.platform != 'win32':
        return {'status': 'engine_unavailable', 'reason': 'Windows.Media.Ocr requires Windows'}
    try:
        result = subprocess.run(['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass',
                                 '-File', str(PS_SCRIPT), '-InfoOnly', '-Language', language],
                                capture_output=True, timeout=60)
        return json.loads(result.stdout.decode('utf-8-sig'))
    except (OSError, subprocess.SubprocessError, ValueError):
        return {'status': 'engine_unavailable', 'reason': 'Windows OCR engine could not be initialized'}


def run_windows_ocr(image, raw_json, language, page):
    try:
        result = subprocess.run(['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass',
                                 '-File', str(PS_SCRIPT), '-InputImagePath', str(image),
                                 '-OutJson', str(raw_json), '-Language', language, '-Page', str(page)],
                                capture_output=True, timeout=60)
        if raw_json.is_file():
            return json.loads(raw_json.read_text(encoding='utf-8-sig'))
        reason = 'Windows OCR returned no result' if result.returncode == 0 else 'Windows OCR failed'
    except (OSError, subprocess.SubprocessError, ValueError):
        reason = 'Windows OCR process could not complete'
    payload = {'engine': ENGINE, 'status': 'engine_error', 'reason': reason, 'lines': []}
    write_json(raw_json, payload)
    return payload


def recognition_objects(raw, transform, page_bbox=None):
    objects = []
    for line_no, line in enumerate(raw.get('lines', [])):
        words = line.get('words', [])
        if not words:
            continue
        boxes = [word['bbox_px'] for word in words]
        line_box = [min(box[0] for box in boxes), min(box[1] for box in boxes),
                    max(box[2] for box in boxes), max(box[3] for box in boxes)]
        entries = [('text-line', line.get('text', ''), line_box, {'line': line_no})]
        entries.extend(('text-word', word['text'], word['bbox_px'], {'line': line_no, 'word': word_no})
                       for word_no, word in enumerate(words))
        for kind, text, bbox, locator in entries:
            geometry = pixel_geometry(bbox, transform)
            if page_bbox is not None:
                x0, y0, x1, y1 = page_bbox
                quad = geometry['quads_pt'][0]
                quad = [min(max(value, x0 if i % 2 == 0 else y0), x1 if i % 2 == 0 else y1)
                        for i, value in enumerate(quad)]
                geometry = {'bbox_pt': [min(quad[::2]), min(quad[1::2]), max(quad[::2]), max(quad[1::2])],
                            'quads_pt': [quad]}
            objects.append({'kind': kind, 'native_locator': locator, 'text': text, 'bbox_px': bbox,
                            **geometry, 'confidence': None, 'confidence_status': 'unavailable',
                            'status': 'unverified'})
    return objects


def recognize_source(source, out_dir, pages, expected_sha256=None, language='ko', dpi=216,
                     max_image_edge=2400):
    source, out_dir = Path(source).resolve(), Path(out_dir).resolve()
    if source.suffix.lower() != '.pdf':
        raise ValueError('Headless recognition currently requires a PDF source')
    source_hash = sha256(source)
    if expected_sha256 is not None and source_hash != expected_sha256:
        raise ValueError('Source hash does not match the expected source')
    with fitz.open(source) as doc:
        validate_pages(pages, len(doc))
        if not math.isfinite(dpi) or dpi <= 0 or max_image_edge < 2:
            raise ValueError('Invalid OCR rendering settings')
        out_dir.mkdir(parents=True, exist_ok=True)
        raw_dir, render_dir = out_dir / 'raw', out_dir / 'renders'
        raw_dir.mkdir(exist_ok=True)
        render_dir.mkdir(exist_ok=True)
        info = windows_engine_info(language)
        evidence_pages = []
        for number in sorted(pages):
            png_path = render_dir / f'page_{number:03}.png'
            record = {'page': number, 'engine': ENGINE, 'method': 'ocr', 'status': 'engine_unavailable',
                      'input': render_page_input(doc[number - 1], png_path, dpi,
                                                 min(max_image_edge, info.get('max_image_dimension', max_image_edge))),
                      'objects': [], 'evidence': {'source_sha256': source_hash, 'language': language,
                                                 'render_png': png_path.relative_to(out_dir).as_posix(),
                                                 'render_sha256': sha256(png_path)}}
            raw_path = raw_dir / f'page_{number:03}_windows_ocr.json'
            if info.get('status') != 'available':
                raw = {'engine': ENGINE, 'status': 'engine_unavailable', 'reason': info.get('reason'),
                       'source_page_1based': number, 'lines': []}
                write_json(raw_path, raw)
                record['error'] = {'code': 'engine_unavailable', 'reason': info.get('reason')}
            else:
                raw = run_windows_ocr(png_path, raw_path, language, number)
                record['evidence']['text_angle_degrees'] = raw.get('text_angle')
                if raw.get('status') == 'recognized':
                    record['objects'] = recognition_objects(raw, record['input']['pixel_to_unrotated'],
                                                            record['input']['bbox_pt'])
                    record['status'] = 'unverified'
                else:
                    record['status'] = raw.get('status', 'engine_error')
                    record['error'] = {'code': record['status'], 'reason': raw.get('reason')}
            record['evidence'].update({'raw_json': raw_path.relative_to(out_dir).as_posix(),
                                       'raw_sha256': sha256(raw_path)})
            evidence_pages.append(record)
    if sha256(source) != source_hash:
        raise ValueError('Source hash changed during recognition')
    statuses = {page['status'] for page in evidence_pages}
    status = 'unverified' if statuses == {'unverified'} else (
        'engine_unavailable' if statuses == {'engine_unavailable'} else 'incomplete')
    payload = {'schema': 'mededu-source-recognition/1', 'source_sha256': source_hash,
               'status': status, 'pages': evidence_pages}
    recognition_path = out_dir / 'recognition.json'
    write_json(recognition_path, payload)
    return {'status': status, 'recognition_path': str(recognition_path), 'source_sha256': source_hash,
            'pages': sorted(pages), 'page_count': len(evidence_pages),
            'object_count': sum(len(page['objects']) for page in evidence_pages),
            'unverified_pages': [page['page'] for page in evidence_pages if page['status'] == 'unverified'],
            'failed_pages': [page['page'] for page in evidence_pages if page['status'] != 'unverified']}


def main():
    sys.stdout.reconfigure(encoding='utf-8')
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('--out', required=True, type=Path)
    parser.add_argument('--pages', required=True)
    parser.add_argument('--source-sha256')
    parser.add_argument('--language', default='ko')
    parser.add_argument('--dpi', type=float, default=216)
    parser.add_argument('--max-image-edge', type=int, default=2400)
    args = parser.parse_args()
    try:
        with fitz.open(args.source) as doc:
            pages = parse_pages(args.pages, len(doc))
        summary = recognize_source(args.source, args.out, pages, args.source_sha256,
                                   args.language, args.dpi, args.max_image_edge)
    except (OSError, ValueError, fitz.FileDataError) as error:
        print(json.dumps({'status': 'error', 'error': str(error)}, ensure_ascii=False))
        return 2
    print(json.dumps(summary, ensure_ascii=False))
    return 0 if summary['status'] == 'unverified' else 3


if __name__ == '__main__':
    sys.exit(main())
