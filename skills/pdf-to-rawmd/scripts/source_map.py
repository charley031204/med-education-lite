#!/usr/bin/env python3
"""Persist native evidence and explicit RAW links; CLI summaries contain no body."""
import argparse
import contextlib
import hashlib
import importlib.util
import io
import json
import math
import re
import sys
import tempfile
import zipfile
from pathlib import Path

import fitz

SCHEMA = 'mededu-source-map/1'
VERSION = '1'
FIELDS = ('geometry', 'text', 'style', 'native', 'image', 'table', 'relationships')


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def load(path):
    return json.loads(Path(path).read_text(encoding='utf-8'))


def plain(value):
    """Preserve native structures including path primitives, without binary dumps."""
    if isinstance(value, bytes):
        return {'sha256': hashlib.sha256(value).hexdigest(), 'byte_count': len(value)}
    if isinstance(value, dict):
        return {str(k): plain(v) for k, v in value.items()}
    if isinstance(value, fitz.Quad):
        return [v for point in value for v in point]
    if isinstance(value, (tuple, list, fitz.Rect, fitz.Point, fitz.Matrix)):
        return [plain(v) for v in value]
    return value


def save(path, data):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    encoded = json.dumps(plain(data), ensure_ascii=False, indent=2, allow_nan=False) + '\n'
    with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', dir=path.parent, delete=False) as stream:
        temporary = Path(stream.name)
        stream.write(encoded)
    try:
        temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)


def bundle_path(root, relative):
    target = (Path(root) / relative).resolve()
    if not target.is_relative_to(Path(root).resolve()):
        raise ValueError('Bundle path escapes source-map')
    return target


def identity(sha, page, locator, kind):
    key = f'{VERSION}:{sha}:{page}:{locator}'.encode('utf-8')
    return f'p{page:03}:{kind}:{hashlib.sha256(key).hexdigest()[:20]}'


def object_record(sha, page, locator, kind, bbox=None, parent=None, z_order=None, **fields):
    result = {'id': identity(sha, page, locator, kind), 'kind': kind,
              'native_locator': locator, 'parent_id': parent, 'z_order': z_order,
              'bbox_pt': plain(bbox), 'quads_pt': None,
              'geometry_status': 'available' if bbox is not None else 'unavailable',
              'evidence_refs': [], 'recognition': {'method': 'native', 'confidence': None,
                                                   'confidence_status': 'not_provided', 'status': 'extracted'}}
    result.update(fields)
    return result


def asset(root, blob, extension, role, artifacts):
    sha = hashlib.sha256(blob).hexdigest()
    relative = f'media/{sha}.{extension}'
    path = root / relative
    if not path.exists():
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(blob)
        artifacts.append({'path': relative, 'sha256': sha, 'role': role})
    return {'path': relative, 'sha256': sha}


def pdf_pages(source, root, sha, artifacts):
    pages = []
    with fitz.open(source) as doc:
        for number, page in enumerate(doc, 1):
            crop_box, rotation = fitz.Rect(page.cropbox), page.rotation
            raw = page.get_text('rawdict', flags=fitz.TEXT_PRESERVE_LIGATURES | fitz.TEXT_PRESERVE_WHITESPACE | fitz.TEXT_MEDIABOX_CLIP)
            rawpath = f'evidence/page_{number:03}_native.json'
            objects = []
            for bi, block in enumerate(raw.get('blocks', [])):
                if block['type'] != 0:
                    continue
                blocktext = '\n'.join(''.join(c['c'] for s in line['spans'] for c in s['chars']) for line in block['lines'])
                b = object_record(sha, number, f'block/{bi}', 'text-block', block['bbox'], text=blocktext)
                objects.append(b)
                for li, line in enumerate(block['lines']):
                    prefix = f'block/{bi}/line/{li}'
                    text = ''.join(c['c'] for s in line['spans'] for c in s['chars'])
                    l = object_record(sha, number, prefix, 'text-line', line['bbox'], b['id'], text=text,
                                      native={'dir': line['dir'], 'wmode': line['wmode']})
                    objects.append(l)
                    for si, span in enumerate(line['spans']):
                        locator = f'{prefix}/span/{si}'
                        text = ''.join(c['c'] for c in span['chars'])
                        s = object_record(sha, number, locator, 'text-span', span['bbox'], l['id'], text=text,
                                          style={k: v for k, v in span.items() if k not in ('chars', 'bbox', 'origin')},
                                          native={'origin': span['origin']})
                        s['quads_pt'] = [plain(fitz.recover_span_quad(line['dir'], span))]
                        objects.append(s)
                        for ci, char in enumerate(span['chars']):
                            c = object_record(sha, number, f'{locator}/char/{ci}', 'text-char', char['bbox'], s['id'],
                                              text=char['c'], native=char)
                            c['quads_pt'] = [plain(fitz.recover_char_quad(line['dir'], span, char))]
                            objects.append(c)
            words = page.get_text('words')
            for wi, word in enumerate(words):
                objects.append(object_record(sha, number, f'word/{wi}', 'text-word', word[:4], text=word[4],
                                             native={'block': word[5], 'line': word[6], 'word': word[7]}))
            image_infos = page.get_image_info(xrefs=True, hashes=True)
            for ii, info in enumerate(image_infos):
                xref = info.get('xref', 0)
                image = {'xref': xref, 'transform': plain(info.get('transform')), 'clip_status': 'not_provided',
                         'width': info['width'], 'height': info['height']}
                if xref:
                    extracted = doc.extract_image(xref)
                    image.update(asset(root, extracted['image'], extracted['ext'], 'native-image', artifacts))
                    image['mask_xref'] = extracted.get('smask', 0)
                    if image['mask_xref']:
                        mask = doc.extract_image(image['mask_xref'])
                        image['mask'] = asset(root, mask['image'], mask['ext'], 'native-image-mask', artifacts)
                else:
                    # Inline image bytes are available through the image blocks.
                    match = next((b for b in page.get_text('dict')['blocks']
                                  if b['type'] == 1 and tuple(b['bbox']) == tuple(info['bbox'])), None)
                    if match and match.get('image'):
                        image.update(asset(root, match['image'], match['ext'], 'inline-image', artifacts))
                    else:
                        image['asset_status'] = 'unavailable'
                objects.append(object_record(sha, number, f'image-placement/{ii}', 'image', info['bbox'],
                                             z_order=info.get('number'), image=image, native=info))
            try:
                drawings = page.get_drawings(extended=True)
            except TypeError:
                drawings = page.get_drawings()
            for di, drawing in enumerate(drawings):
                objects.append(object_record(sha, number, f'drawing/{di}', 'vector', drawing.get('rect'),
                                             z_order=drawing.get('seqno'), path_data=drawing,
                                             native={'primitive_status': 'retained', 'render_fidelity': 'unverified'}))
            annotations = []
            for ai, annot in enumerate(page.annots() or []):
                details = {'xref': annot.xref, 'type': annot.type, 'info': annot.info, 'colors': annot.colors,
                           'opacity': annot.opacity, 'vertices': annot.vertices}
                annotations.append(details)
                objects.append(object_record(sha, number, f'annotation/{annot.xref}', 'annotation', annot.rect, native=details))
            widgets = []
            for widget in page.widgets() or []:
                details = {k: getattr(widget, k, None) for k in ('xref', 'field_name', 'field_value', 'field_type',
                           'field_flags', 'field_label', 'text_font', 'text_fontsize')}
                widgets.append(details)
                objects.append(object_record(sha, number, f'widget/{widget.xref}', 'widget', widget.rect, native=details))
            links = page.get_links()
            for ni, link in enumerate(links):
                # Link rectangles are displayed-page coordinates, unlike text
                # and annotation bboxes. Keep the native dictionary unchanged.
                bbox = fitz.Rect(link['from']) * page.derotation_matrix if link.get('from') is not None else None
                objects.append(object_record(sha, number, f'link/{ni}', 'link', bbox, relations=link))
            table_status = 'unsupported'
            tables = []
            if hasattr(page, 'find_tables'):
                try:
                    # PyMuPDF's detector temporarily resets CropBox and, in some
                    # versions, does not restore it. Snapshot geometry and restore
                    # in finally; detector bboxes remain explicitly native evidence.
                    # Run with rotation zero so the detector does not rewrite
                    # content streams into displayed coordinates.
                    page.set_rotation(0)
                    with contextlib.redirect_stdout(io.StringIO()):
                        found = page.find_tables()
                    for ti, table in enumerate(found.tables):
                        data = {'method': 'pymupdf.find_tables', 'status': 'detected_unverified',
                                'cells': table.cells, 'row_count': table.row_count, 'col_count': table.col_count,
                                'text': table.extract(), 'header': {'names': table.header.names, 'bbox': table.header.bbox,
                                                                 'cells': table.header.cells, 'external': table.header.external}}
                        tables.append(data)
                        offset = page.cropbox_position - fitz.Point(crop_box.x0, crop_box.y0)
                        bbox = [table.bbox[0] + offset.x, table.bbox[1] + offset.y,
                                table.bbox[2] + offset.x, table.bbox[3] + offset.y]
                        data['detector_to_unrotated'] = [1, 0, 0, 1, offset.x, offset.y]
                        objects.append(object_record(sha, number, f'table/{ti}', 'table', bbox, table=data))
                    table_status = 'detected_unverified' if tables else 'no_tables_detected'
                except Exception as exc:
                    table_status = f'detector_failed:{type(exc).__name__}'
                finally:
                    page.set_cropbox(crop_box)
                    page.set_rotation(rotation)
            evidence = {'text': raw, 'words': words, 'images': image_infos, 'drawings': drawings,
                        'annotations': annotations, 'widgets': widgets, 'links': links, 'tables': tables,
                        'content_stream_xrefs': page.get_contents(), 'bbox_log': page.get_bboxlog()}
            save(root / rawpath, evidence)
            artifacts.append({'path': rawpath, 'sha256': digest(root / rawpath), 'role': 'native-evidence'})
            for obj in objects:
                obj['evidence_refs'] = [rawpath]
            has_text = any(o['kind'] == 'text-block' and o['text'].strip() for o in objects)
            has_images = any(o['kind'] == 'image' for o in objects)
            pages.append({'page': number, 'geometry': {'media_box_pt': plain(page.mediabox),
                         'crop_box_pt': plain(page.cropbox), 'crop_offset_pt': plain(page.cropbox_position),
                         'rotation_degrees': page.rotation, 'size_pt': [page.cropbox.width, page.cropbox.height],
                         'display_size_pt': [page.rect.width, page.rect.height], 'native_to_unrotated': [1, 0, 0, 1, 0, 0],
                         'unrotated_to_display': plain(page.rotation_matrix), 'space': 'unrotated-page', 'unit': 'pt'},
                         'objects': objects, 'coverage': {'native_inventory': 'complete', 'tables': table_status,
                         'recognition': 'requires_visual_review' if has_text and has_images else
                         ('native_text_only_unreviewed' if has_text else 'requires_ocr_or_visual_review')}})
    return pages


def local_module(name):
    spec = importlib.util.spec_from_file_location(f'mededu_{name}', Path(__file__).with_name(f'{name}.py'))
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def pptx_pages(source, root, sha, artifacts):
    adapter = local_module('extract_pptx')
    native = root / 'evidence/pptx'
    manifest = adapter.extract_pptx(source, native, _emit_source_map=False)
    package_parts = []
    with zipfile.ZipFile(source) as package:
        for member in package.infolist():
            if member.is_dir():
                continue
            blob = package.read(member)
            relative = f'evidence/pptx/package/{member.filename}'
            path = bundle_path(root, relative)
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(blob)
            package_parts.append({'native_part': member.filename, 'path': relative,
                                  'sha256': hashlib.sha256(blob).hexdigest()})
    save(native / 'package-index.json', {'schema': 'mededu-pptx-package-evidence/1', 'parts': package_parts})
    width, height = (v / 12700 for v in manifest['slide_size_emu'])
    pages = []
    for item in manifest['slides']:
        number = item['page']
        data = load(native / item['file'])
        objects = []

        def shapes(items, parent=None, prefix=''):
            for order, shape in enumerate(items):
                locator = f'{prefix}shape/{shape["id"]}'
                x, y, w, h = shape['box_emu']
                box = [x / 12700, y / 12700, (x + w) / 12700, (y + h) / 12700] if parent is None and not shape['rotation'] else None
                kind = 'group' if 'children' in shape else 'shape'
                obj = object_record(sha, number, locator, kind, box, parent, order,
                                    native=shape, style={'paragraphs': shape.get('paragraphs', [])},
                                    text='\n'.join(p['text'] for p in shape.get('paragraphs', [])),
                                    geometry_status='available' if box else 'unavailable',
                                    geometry_note='raw EMU transforms retained; rotated/group-child synthesis unsupported' if box is None else None)
                obj['evidence_refs'] = [f'evidence/pptx/{item["file"]}']
                objects.append(obj)
                if 'image' in shape:
                    image = dict(shape['image'])
                    image.update(asset(root, (native / image['file']).read_bytes(), Path(image['file']).suffix[1:], 'native-image', artifacts))
                    obj['image'] = image
                if 'table' in shape:
                    obj['table'] = {'cells': shape['table'], 'geometry_status': 'unavailable', 'method': 'native',
                                    'status': 'extracted', 'note': 'cell text/style/merge preserved; glyph coordinates not available'}
                if 'children' in shape:
                    shapes(shape['children'], obj['id'], prefix)
        shapes(data['shapes'])
        for ii, inherited in enumerate(data['inherited']):
            objects.append(object_record(sha, number, f'inherited/{ii}', 'inherited', native=inherited,
                                         geometry_status='unavailable', text='\n'.join(inherited['text'])))
            shapes(inherited.get('shapes', []), prefix=f'inherited/{inherited["kind"]}/')
        pages.append({'page': number, 'geometry': {'media_box_pt': [0, 0, width, height], 'crop_box_pt': [0, 0, width, height],
                      'rotation_degrees': 0, 'size_pt': [width, height], 'display_size_pt': [width, height],
                      'native_to_unrotated': [1 / 12700, 0, 0, 1 / 12700, 0, 0], 'unrotated_to_display': [1, 0, 0, 1, 0, 0],
                      'space': 'unrotated-page', 'unit': 'pt'}, 'objects': objects,
                      'coverage': {'native_inventory': 'complete', 'recognition': 'requires_visual_review', 'tables': 'native'},
                      'review_reasons': data['review_reasons'], 'relationships': data['relationships'],
                      'speaker_notes': data['speaker_notes'], 'hidden': data['hidden']})
    for path in native.rglob('*'):
        if path.is_file():
            artifacts.append({'path': path.relative_to(root).as_posix(), 'sha256': digest(path), 'role': 'pptx-native-evidence'})
    return pages


def page_view(page):
    lines = [f'Source page {page["page"]}; recognition: {page["coverage"]["recognition"]}']
    for obj in page['objects']:
        if obj['kind'] in ('text-block', 'shape', 'group', 'recognized-text'):
            lines.append(f'\n[object {obj["id"]}: {obj["kind"]}]')
            if obj.get('text'):
                lines.append(obj['text'])
            if 'table' in obj:
                for row in obj['table'].get('cells', []):
                    lines.append(' | '.join(c.get('text', '') for c in row))
        elif obj['kind'] in ('image', 'vector', 'table', 'figure-crop', 'annotation', 'widget', 'link', 'inherited'):
            lines.append(f'\n[object {obj["id"]}: {obj["kind"]}; inspect selected detail]')
    return '\n'.join(lines) + '\n'


def store_page(root, page, manifest):
    number = page['page']
    detail = f'pages/page_{number:03}.json'
    view = f'views/page_{number:03}.txt'
    save(root / detail, page)
    (root / view).parent.mkdir(exist_ok=True)
    (root / view).write_text(page_view(page), encoding='utf-8')
    entry = {'number': number, 'detail_path': detail, 'text_view_path': view,
             'sha256': digest(root / detail), 'text_view_sha256': digest(root / view), 'object_count': len(page['objects'])}
    manifest['pages'] = [p for p in manifest['pages'] if p['number'] != number] + [entry]
    manifest['pages'].sort(key=lambda p: p['number'])


def extract_source_map(source: Path, out_dir: Path) -> dict:
    source, root = Path(source).resolve(), Path(out_dir).resolve()
    if source.suffix.lower() not in ('.pdf', '.pptx'):
        raise ValueError('Expected PDF or native PPTX')
    sha = digest(source)
    root.mkdir(parents=True, exist_ok=False)
    (root / 'evidence').mkdir()
    (root / 'media').mkdir()
    artifacts = []
    pages = (pdf_pages if source.suffix.lower() == '.pdf' else pptx_pages)(source, root, sha, artifacts)
    manifest = {'schema': SCHEMA, 'source': {'path_hint': str(source), 'sha256': sha, 'format': source.suffix[1:].lower(),
                'page_count': len(pages)}, 'extractor': {'name': 'mededu-native-source-map', 'version': VERSION},
                'coordinate_system': {'unit': 'pt', 'origin': 'top-left', 'space': 'unrotated-page'},
                'inventory_pages': [p['page'] for p in pages], 'raw_pages': [], 'pages': [], 'artifacts': artifacts,
                'status': {'inventory': 'complete', 'mapping': 'pending', 'recognition': 'unreviewed'}}
    for page in pages:
        store_page(root, page, manifest)
    save(root / 'links.json', {'schema': 'mededu-raw-links/1', 'raw_md_path': None, 'raw_md_sha256': None, 'entries': []})
    manifest['links_sha256'] = digest(root / 'links.json')
    save(root / 'manifest.json', manifest)
    return manifest


def read_page(root, page):
    manifest = load(Path(root) / 'manifest.json')
    entry = next((p for p in manifest['pages'] if p['number'] == page), None)
    if entry is None:
        raise ValueError(f'Unknown page: {page}')
    path = bundle_path(root, entry['detail_path'])
    if digest(path) != entry['sha256']:
        raise ValueError(f'Stale page evidence: {page}')
    return load(path)


def inspect_source_map(map_dir: Path, page: int, object_id: str, field: str) -> dict:
    if field not in FIELDS:
        raise ValueError(f'Unknown field: {field}')
    validation = validate_source_map(map_dir)
    if validation['status'] != 'valid':
        raise ValueError('Stale source-map: ' + ', '.join(validation['errors']))
    data = read_page(map_dir, page)
    obj = next((o for o in data['objects'] if o['id'] == object_id), None)
    if obj is None:
        raise ValueError(f'Unknown object: {object_id}')
    if field == 'geometry':
        return {'id': object_id, **{k: obj[k] for k in ('bbox_pt', 'quads_pt', 'geometry_status')},
                'page_geometry': data['geometry']}
    if field == 'relationships':
        return {'id': object_id, 'relationships': {'parent_id': obj['parent_id'],
                'child_ids': [o['id'] for o in data['objects'] if o.get('parent_id') == object_id],
                'relations': obj.get('relations', {})}}
    key = {'relationships': 'relations'}.get(field, field)
    if key not in obj:
        raise ValueError(f'Object has no {field}: {object_id}')
    return {'id': object_id, field: obj[key]}


def anchors(data):
    pattern = re.compile(rb'<!--\s*(/?)raw:block\s+([A-Za-z0-9_.:-]+)\s*-->')
    result, opened = {}, None
    for match in pattern.finditer(data):
        close, key = match[1], match[2].decode('ascii')
        if not close:
            if opened or key in result:
                raise ValueError(f'Nested or duplicate RAW anchor: {key}')
            opened = (key, match.end())
        else:
            if not opened or opened[0] != key:
                raise ValueError(f'Unpaired RAW anchor: {key}')
            result[key] = [opened[1], match.start()]
            opened = None
    if opened:
        raise ValueError('Unclosed RAW anchor')
    return result


def anchor_pages(data, ranges):
    """Require page ownership and complete logical-block coverage after page 1."""
    markers = list(re.finditer(rb'(?m)^<!-- page (\d+) -->\r?$', data))
    if not markers:
        raise ValueError('RAW requires canonical page markers')
    numbers = [int(m[1]) for m in markers]
    if numbers != sorted(set(numbers)) or any(n < 1 for n in numbers):
        raise ValueError('Duplicate or unordered RAW page markers')
    owners = {}
    masked = bytearray(data)
    for key, (start, end) in ranges.items():
        before = [m for m in markers if m.start() < start]
        if not before or any(start <= m.start() < end for m in markers):
            raise ValueError('RAW blocks must belong to one page outside page markers')
        owners[key] = int(before[-1][1])
        masked[start:end] = b' ' * (end - start)
    rest = bytes(masked)[markers[0].start():]
    rest = re.sub(rb'(?m)^<!-- page \d+ -->\r?$', b'', rest)
    rest = re.sub(rb'<!--\s*/?raw:block\s+[A-Za-z0-9_.:-]+\s*-->', b'', rest)
    if rest.strip():
        raise ValueError('RAW page content outside explicit block anchors')
    return owners


def object_index(root):
    manifest = load(Path(root) / 'manifest.json')
    index = {}
    for page in manifest['inventory_pages']:
        for obj in read_page(root, page)['objects']:
            if obj['id'] in index:
                raise ValueError('Duplicate source object ID')
            index[obj['id']] = page
    return index


def link_raw(map_dir: Path, raw_md: Path, chunk_maps: list[Path]) -> dict:
    root, raw_md = Path(map_dir), Path(raw_md).resolve()
    validation = validate_source_map(root)
    # An explicit link command rebuilds current MD links. Native/media evidence
    # remains immutable; old MD/links hashes are only reused by normal validation.
    rebind_errors = ('stale_raw_md', 'stale_links', 'stale_raw_block:', 'invalid_raw_anchor:',
                     'invalid_raw_source_ids:', 'unmapped_raw_anchors')
    errors = [error for error in validation['errors'] if not error.startswith(rebind_errors)]
    if errors:
        raise ValueError('Stale source-map: ' + ', '.join(errors))
    manifest = load(root / 'manifest.json')
    data = raw_md.read_bytes()
    ranges = anchors(data)
    owners = anchor_pages(data, ranges)
    index = object_index(root)
    entries, seen = [], set()
    for chunkpath in chunk_maps:
        chunk = load(chunkpath)
        if chunk.get('schema') != 'mededu-source-map-chunk/1' or chunk.get('source_sha256') != manifest['source']['sha256']:
            raise ValueError('Invalid chunk schema or source hash')
        chunkmd = Path(chunk.get('chunk_md_path', str(Path(chunkpath).with_suffix('').with_suffix('.md'))))
        if not chunkmd.is_absolute():
            chunkmd = Path(chunkpath).parent / chunkmd
        if not chunkmd.exists() or digest(chunkmd) != chunk.get('chunk_md_sha256'):
            raise ValueError('Stale or missing chunk MD')
        chunkbytes = chunkmd.read_bytes()
        chunkranges = anchors(chunkbytes)
        chunkowners = anchor_pages(chunkbytes, chunkranges)
        for block in chunk['blocks']:
            key, number, ids = block['id'], block['page'], block['source_ids']
            if key in seen or key not in ranges or key not in chunkranges:
                raise ValueError(f'Missing or duplicate explicit anchor: {key}')
            if number not in manifest['inventory_pages'] or owners[key] != number or chunkowners[key] != number:
                raise ValueError(f'RAW page ownership differs from mapping: {key}')
            if not ids and (block['status'] not in ('missing', 'unmapped', 'unverified') or not block.get('reason', '').strip()):
                raise ValueError(f'Unresolved source IDs require explicit status and reason: {key}')
            if any(sid not in index or index[sid] != number for sid in ids):
                raise ValueError(f'Unknown or wrong-page source IDs: {key}')
            start, end = ranges[key]
            cs, ce = chunkranges[key]
            if data[start:end] != chunkbytes[cs:ce]:
                raise ValueError(f'Final RAW block differs from mapped chunk: {key}')
            entries.append({'anchor': key, 'page': number, 'source_ids': ids, 'byte_range': [start, end],
                            'content_sha256': hashlib.sha256(data[start:end]).hexdigest(),
                            'relation': block['relation'], 'status': block['status'],
                            **({'reason': block['reason']} if block.get('reason') else {})})
            seen.add(key)
    if not entries or seen != set(ranges):
        raise ValueError('RAW anchors without explicit mappings')
    entries.sort(key=lambda e: e['byte_range'][0])
    save(root / 'links.json', {'schema': 'mededu-raw-links/1', 'raw_md_path': str(raw_md),
                             'raw_md_sha256': digest(raw_md), 'entries': entries})
    manifest['raw_pages'] = sorted({e['page'] for e in entries})
    manifest['status']['mapping'] = 'linked' if all(e['status'] == 'verified' for e in entries) else 'pending_review'
    manifest['links_sha256'] = digest(root / 'links.json')
    save(root / 'manifest.json', manifest)
    return {'status': manifest['status']['mapping'], 'entry_count': len(entries), 'raw_pages': manifest['raw_pages'],
            'rebuilt': True, 'unresolved_count': sum(not e['source_ids'] or e['status'] != 'verified' for e in entries),
            'links_path': str((root / 'links.json').resolve()), 'raw_md_sha256': digest(raw_md)}


def checked_box(box):
    if len(box) != 4 or any(not isinstance(v, (int, float)) or not math.isfinite(v) for v in box) or box[2] <= box[0] or box[3] <= box[1]:
        raise ValueError('Expected finite, nonempty bbox_pt')
    return list(box)


def register_crop(map_dir: Path, page: int, object_ids: list[str], bbox_pt: list[float], png_path: Path) -> dict:
    from PIL import Image
    root, png_path = Path(map_dir), Path(png_path).resolve()
    manifest = load(root / 'manifest.json')
    if digest(manifest['source']['path_hint']) != manifest['source']['sha256']:
        raise ValueError('Stale source hash')
    data = read_page(root, page)
    ids = {o['id'] for o in data['objects']}
    if not object_ids or any(oid not in ids for oid in object_ids):
        raise ValueError('Crop requires known member IDs on its page')
    box = checked_box(bbox_pt)
    size = data['geometry']['size_pt']
    if box[0] < 0 or box[1] < 0 or box[2] > size[0] or box[3] > size[1]:
        raise ValueError('Crop bbox outside unrotated page')
    with Image.open(png_path) as image:
        w, h = image.size
    rotation = fitz.Matrix(*data['geometry']['unrotated_to_display'])
    displayed = fitz.Rect(box) * rotation
    pixel_to_unrotated = fitz.Matrix(displayed.width / w, 0, 0, displayed.height / h,
                                     displayed.x0, displayed.y0) * ~rotation
    image = asset(root, png_path.read_bytes(), 'png', 'approved-crop', manifest['artifacts'])
    image.update({'source_path_hint': str(png_path), 'pixel_size': [w, h],
                  'pixel_to_unrotated': list(pixel_to_unrotated)})
    obj = object_record(manifest['source']['sha256'], page, f'approved-crop/{png_path.name}', 'figure-crop', box,
                        image=image, relations={'member_ids': object_ids}, recognition={'method': 'derived-crop',
                        'confidence': None, 'confidence_status': 'not_provided', 'status': 'approved_geometry'})
    data['objects'] = [o for o in data['objects'] if o['id'] != obj['id']] + [obj]
    store_page(root, data, manifest)
    save(root / 'manifest.json', manifest)
    return {'id': obj['id'], 'page': page, 'bbox_pt': box, 'sha256': image['sha256'], 'status': 'registered'}


def import_recognition(map_dir: Path, recognition_json: Path) -> dict:
    root, recognition_json = Path(map_dir), Path(recognition_json)
    manifest = load(root / 'manifest.json')
    document = load(recognition_json)
    if document.get('schema') != 'mededu-source-recognition/1' or document.get('source_sha256') != manifest['source']['sha256']:
        raise ValueError('Invalid recognition schema or source hash')
    if digest(manifest['source']['path_hint']) != manifest['source']['sha256']:
        raise ValueError('Stale source hash')
    numbers = [p['page'] for p in document['pages']]
    if len(numbers) != len(set(numbers)) or not numbers or len(numbers) > 15:
        raise ValueError('Recognition worker must have 1..15 distinct pages')
    pending, copied_evidence = [], []
    evidence = f'evidence/recognition_{digest(recognition_json)}.json'
    count = 0
    for recognized in document['pages']:
        number = recognized['page']
        page = read_page(root, number)
        input_info = recognized['input']
        checked_box(input_info['bbox_pt'])
        matrix = input_info['pixel_to_unrotated']
        if len(matrix) != 6 or any(not math.isfinite(v) for v in matrix) or abs(matrix[0] * matrix[3] - matrix[1] * matrix[2]) < 1e-12:
            raise ValueError('Recognition requires finite pixel-to-page affine')
        refs = [evidence]
        for pathkey, hashkey in [('render_png', 'render_sha256'), ('raw_json', 'raw_sha256')]:
            provided = recognized.get('evidence', {}).get(pathkey)
            if provided:
                path = Path(provided)
                if not path.is_absolute():
                    path = recognition_json.parent / path
                sha = digest(path)
                if sha != recognized['evidence'].get(hashkey):
                    raise ValueError('Stale recognition input evidence hash')
                relative = f'evidence/{sha}{path.suffix}'
                copied_evidence.append((relative, path.read_bytes(), sha))
                refs.append(relative)
        for item in recognized['objects']:
            box = checked_box(item['bbox_pt'])
            confidence = item.get('confidence')
            if confidence is not None and (not isinstance(confidence, (int, float)) or not math.isfinite(confidence)):
                raise ValueError('Invalid recognition confidence')
            native_locator = json.dumps(item['native_locator'], sort_keys=True, ensure_ascii=False)
            locator = f'recognition/{recognized["engine"]}/{recognized["method"]}/{native_locator}'
            obj = object_record(manifest['source']['sha256'], number, locator, 'recognized-text', box,
                                text=item['text'], quads_pt=item.get('quads_pt'), evidence_refs=refs, native=item,
                                recognition={'method': recognized['method'], 'engine': recognized['engine'],
                                'confidence': confidence, 'confidence_status': 'provided' if confidence is not None else 'not_provided',
                                'status': item.get('status', 'pending_review'), 'input': input_info})
            page['objects'] = [o for o in page['objects'] if o['id'] != obj['id']] + [obj]
            count += 1
        page['coverage']['recognition'] = ('recognition_imported_pending_review' if recognized['objects'] else
                                         recognized.get('status', 'recognition_empty_pending_review'))
        pending.append(page)
    (root / evidence).write_bytes(recognition_json.read_bytes())
    manifest['artifacts'].append({'path': evidence, 'sha256': digest(root / evidence), 'role': 'recognition-evidence'})
    existing_paths = {a['path'] for a in manifest['artifacts']}
    for relative, blob, sha in copied_evidence:
        if relative not in existing_paths:
            (root / relative).write_bytes(blob)
            manifest['artifacts'].append({'path': relative, 'sha256': sha, 'role': 'recognition-input'})
            existing_paths.add(relative)
    for page in pending:
        store_page(root, page, manifest)
    save(root / 'manifest.json', manifest)
    return {'status': 'imported_pending_review', 'pages': numbers, 'object_count': count, 'evidence_path': evidence}


def validate_source_map(map_dir: Path, raw_md: Path | None = None) -> dict:
    root, errors, warnings, count = Path(map_dir), [], [], 0
    try:
        manifest = load(root / 'manifest.json')
        if manifest.get('schema') != SCHEMA:
            raise ValueError('Unsupported source-map schema')
        if not re.fullmatch(r'[0-9a-f]{64}', manifest['source']['sha256']):
            errors.append('malformed_source_hash')
        source = Path(manifest['source']['path_hint'])
        if not source.is_file() or digest(source) != manifest['source']['sha256']:
            errors.append('stale_source')
        expected = list(range(1, manifest['source']['page_count'] + 1))
        if manifest['inventory_pages'] != expected or [p['number'] for p in manifest['pages']] != expected:
            errors.append('incomplete_native_page_inventory')
        index = {}
        for entry in manifest['pages']:
            number = entry['number']
            for key, hashkey in [('detail_path', 'sha256'), ('text_view_path', 'text_view_sha256')]:
                file = bundle_path(root, entry[key])
                if not file.is_file() or digest(file) != entry[hashkey]:
                    errors.append(f'stale_{key}:page_{number}')
            page = load(bundle_path(root, entry['detail_path']))
            if page['page'] != number or len(page['objects']) != entry['object_count']:
                errors.append(f'invalid_page_metadata:{number}')
            for obj in page['objects']:
                if obj['id'] in index:
                    errors.append(f'duplicate_object_id:{number}')
                index[obj['id']] = number
                if obj.get('image', {}).get('source_path_hint'):
                    image = obj['image']
                    path = Path(image['source_path_hint'])
                    if path.is_file() and digest(path) != image['sha256']:
                        errors.append(f'stale_crop:{number}')
            count += len(page['objects'])
            if page['coverage']['recognition'] != 'reviewed':
                warnings.append(f'recognition_unreviewed:{number}')
        for artifact in manifest['artifacts']:
            path = bundle_path(root, artifact['path'])
            if not path.is_file() or digest(path) != artifact['sha256']:
                errors.append(f'stale_artifact:{artifact["path"]}')
        links = load(root / 'links.json')
        if links.get('schema') != 'mededu-raw-links/1' or digest(root / 'links.json') != manifest['links_sha256']:
            errors.append('stale_links')
        rawpath = Path(raw_md) if raw_md is not None else (Path(links['raw_md_path']) if links.get('raw_md_path') else None)
        if links['entries']:
            if rawpath is None or not rawpath.is_file() or digest(rawpath) != links['raw_md_sha256']:
                errors.append('stale_raw_md')
            else:
                data = rawpath.read_bytes()
                ranges = anchors(data)
                owners = anchor_pages(data, ranges)
                seen = set()
                for entry in links['entries']:
                    key = entry['anchor']
                    if key in seen or ranges.get(key) != entry['byte_range']:
                        errors.append(f'invalid_raw_anchor:{key}')
                    seen.add(key)
                    start, end = entry['byte_range']
                    if hashlib.sha256(data[start:end]).hexdigest() != entry['content_sha256']:
                        errors.append(f'stale_raw_block:{key}')
                    if any(index.get(sid) != entry['page'] for sid in entry['source_ids']):
                        errors.append(f'invalid_raw_source_ids:{key}')
                    if owners.get(key) != entry['page']:
                        errors.append(f'invalid_raw_page_ownership:{key}')
                    if not entry['source_ids'] and (entry['status'] not in ('missing', 'unmapped', 'unverified') or not entry.get('reason')):
                        errors.append(f'invalid_unresolved_raw_link:{key}')
                if seen != set(ranges):
                    errors.append('unmapped_raw_anchors')
            linked = {sid for entry in links['entries'] for sid in entry['source_ids']}
            unresolved = sum(not entry['source_ids'] or entry['status'] != 'verified' for entry in links['entries'])
            if unresolved:
                warnings.append(f'unresolved_raw_links:{unresolved}')
            for entry in manifest['pages']:
                if entry['number'] not in manifest['raw_pages']:
                    continue
                page = load(bundle_path(root, entry['detail_path']))
                by_id = {o['id']: o for o in page['objects']}

                def covered(obj):
                    current = obj
                    visited = set()
                    while current is not None and current['id'] not in visited:
                        if current['id'] in linked:
                            return True
                        visited.add(current['id'])
                        current = by_id.get(current.get('parent_id'))
                    children = [o for o in page['objects'] if o.get('parent_id') == obj['id']]
                    return bool(children) and all(c['id'] in linked for c in children)

                unmapped = [o for o in page['objects'] if o['kind'] in ('text-span', 'recognized-text', 'shape')
                            and o.get('text', '').strip() and not covered(o)]
                if unmapped:
                    warnings.append(f'unmapped_text:{entry["number"]}:{len(unmapped)}')
        elif raw_md is not None:
            errors.append('raw_mapping_missing')
    except (ValueError, KeyError, TypeError, OSError, json.JSONDecodeError) as exc:
        errors.append(f'invalid_bundle:{type(exc).__name__}:{str(exc)}')
    return {'status': 'invalid' if errors else 'valid', 'errors': errors, 'warnings': warnings,
            'object_count': count, 'total_pages': len(manifest.get('pages', [])) if 'manifest' in locals() else 0,
            'semantic_status': 'unreviewed' if warnings else 'reviewed'}


def summary_source_map(root):
    manifest = load(Path(root) / 'manifest.json')
    return {'schema': manifest['schema'], 'bundle': str(Path(root).resolve()), 'source_sha256': manifest['source']['sha256'],
            'total_pages': manifest['source']['page_count'], 'object_count': sum(p['object_count'] for p in manifest['pages']),
            'status': manifest['status'], 'raw_pages': manifest['raw_pages']}


def packet_source_map(root, pages):
    if not pages or len(pages) > 15 or len(set(pages)) != len(pages):
        raise ValueError('Packet requires 1..15 distinct pages for a fresh worker')
    validation = validate_source_map(root)
    if validation['status'] != 'valid':
        raise ValueError('Stale source-map: ' + ', '.join(validation['errors']))
    result = []
    for number in pages:
        page = read_page(root, number)
        result.append({'page': number, 'text_view': page_view(page)})
    return {'schema': 'mededu-source-packet/1', 'pages': result}


def main():
    sys.stdout.reconfigure(encoding='utf-8')
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest='command', required=True)
    extract = commands.add_parser('extract')
    extract.add_argument('source')
    extract.add_argument('--out', required=True)
    for name in ('summary', 'validate', 'packet', 'inspect', 'link', 'import-recognition'):
        sub = commands.add_parser(name)
        sub.add_argument('bundle')
        if name in ('validate', 'link'):
            sub.add_argument('--raw-md', required=name == 'link')
        if name == 'validate':
            sub.add_argument('--summary', action='store_true')
        if name == 'packet':
            sub.add_argument('--pages', required=True)
        if name == 'inspect':
            sub.add_argument('--page', type=int, required=True)
            sub.add_argument('--object', required=True)
            sub.add_argument('--field', choices=FIELDS, required=True)
        if name == 'link':
            sub.add_argument('--chunk-map', action='append', required=True)
        if name == 'import-recognition':
            sub.add_argument('--input', required=True)
    args = parser.parse_args()
    try:
        if args.command == 'extract':
            extract_source_map(Path(args.source), Path(args.out))
            result = summary_source_map(args.out)
        elif args.command == 'summary':
            result = summary_source_map(args.bundle)
        elif args.command == 'validate':
            result = validate_source_map(args.bundle, args.raw_md)
        elif args.command == 'inspect':
            result = inspect_source_map(args.bundle, args.page, args.object, args.field)
        elif args.command == 'packet':
            manifest = load(Path(args.bundle) / 'manifest.json')
            selected = local_module('extract_pptx').selected_slides(args.pages, manifest['source']['page_count'])
            result = packet_source_map(args.bundle, selected)
        elif args.command == 'link':
            result = link_raw(args.bundle, args.raw_md, [Path(p) for p in args.chunk_map])
        else:
            result = import_recognition(args.bundle, Path(args.input))
        print(json.dumps(result, ensure_ascii=False, allow_nan=False))
        if result.get('status') == 'invalid':
            raise SystemExit(2)
    except (ValueError, OSError, KeyError) as exc:
        print(json.dumps({'status': 'invalid', 'error': str(exc)}, ensure_ascii=False))
        raise SystemExit(2)


if __name__ == '__main__':
    main()
