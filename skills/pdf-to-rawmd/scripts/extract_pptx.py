#!/usr/bin/env python3
"""Extract native PPTX evidence, not a visual-fidelity certificate or RAW author."""

import argparse
import hashlib
import importlib.util
import json
import sys
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


def selected_slides(spec, count):
    if not spec:
        return list(range(1, count + 1))
    selected = set()
    for part in spec.split(','):
        ends = part.strip().split('-')
        if len(ends) > 2:
            raise ValueError(f'Invalid slide range: {part}')
        start, end = int(ends[0]), int(ends[-1])
        if not 1 <= start <= end <= count:
            raise ValueError(f'Slide range outside 1..{count}: {part}')
        selected.update(range(start, end + 1))
    return sorted(selected)


def local_name(element):
    return element.tag.rsplit('}', 1)[-1]


def paragraphs(frame):
    result = []
    for p in frame.paragraphs:
        props = p._p.find('{http://schemas.openxmlformats.org/drawingml/2006/main}pPr')
        bullets = [] if props is None else [
            {'type': local_name(e), 'attributes': dict(e.attrib)}
            for e in props if local_name(e).startswith('bu')]
        runs = []
        for r in p.runs:
            rp = r._r.find('{http://schemas.openxmlformats.org/drawingml/2006/main}rPr')
            runs.append({'text': r.text, 'bold': r.font.bold, 'italic': r.font.italic,
                         'size_pt': r.font.size.pt if r.font.size else None,
                         'properties': dict(rp.attrib) if rp is not None else {}})
        result.append({'text': p.text, 'level': p.level, 'bullets': bullets, 'runs': runs})
    return result


def relations(part):
    return [{'id': r.rId, 'type': r.reltype.rsplit('/', 1)[-1],
             'external': r.is_external, 'target': str(r.target_ref)}
            for r in part.rels.values()]


def walk_shapes(shapes):
    for shape in shapes:
        yield shape
        yield from walk_shapes(shape.get('children', []))


def text_view(data):
    """Compact source evidence; retain text once, leave detailed metadata on disk."""
    lines = [f"Source slide {data['page']}" + (' [hidden]' if data['hidden'] else '')]
    for shape in walk_shapes(data['shapes']):
        sid = shape['id']
        paragraphs = shape.get('paragraphs', [])
        has_text = any(p['text'] for p in paragraphs)
        if has_text:
            lines.append(f'\n[object {sid}: text; style available on request]')
            lines.extend(p['text'] for p in paragraphs)
        if 'table' in shape:
            table = shape['table']
            lines.append(f'\n[object {sid}: table {len(table)}x{len(table[0]) if table else 0}]')
            for rownum, row in enumerate(table, 1):
                for colnum, cell in enumerate(row, 1):
                    if cell['covered']:
                        lines.append(f'cell {rownum},{colnum}: [covered by merge]')
                    else:
                        span = f" [span {cell['row_span']}x{cell['col_span']}]" if cell['merge_origin'] else ''
                        lines.append(f"cell {rownum},{colnum}{span}: {cell['text']}")
        if 'image' in shape:
            lines.append(f"\n[object {sid}: image {shape['image']['file']}; inspect displayed appearance]")
        if 'image_error' in shape:
            lines.append(f'\n[object {sid}: unresolved image; inspect source]')
        if 'children' in shape:
            lines.append(f'\n[object {sid}: group; child coordinates are local]')
        if not has_text and not any(k in shape for k in ('table', 'image', 'children', 'image_error')):
            lines.append(f'\n[object {sid}: visual/XML review required]')
    lines.append('\nReview: ' + ', '.join(data['review_reasons']))
    lines.append('Object order is z-order, not a guaranteed reading order; check the source display.')
    return '\n'.join(lines) + '\n'


def inspect_detail(path, field, shape_id=None):
    """Return only an explicitly selected object/field, never the whole slide."""
    data = json.loads(Path(path).read_text(encoding='utf-8'))
    if field in ('review', 'inherited', 'notes'):
        if shape_id is not None:
            raise ValueError(f'{field} is a slide-level field; omit --shape')
        return {'review': data['review_reasons'], 'inherited': data['inherited'],
                'notes': data['speaker_notes']}[field]
    if shape_id is None:
        raise ValueError('An object --shape ID is required for this field')
    shape = next((s for s in walk_shapes(data['shapes']) if s['id'] == shape_id), None)
    if shape is None:
        raise ValueError(f'Unknown object: {shape_id}')
    if field == 'geometry':
        return {k: shape[k] for k in ('id', 'box_emu', 'rotation', 'transforms')}
    if field == 'style':
        return {'id': shape_id, 'paragraphs': shape.get('paragraphs', [])}
    if field in ('image', 'table'):
        if field not in shape:
            raise ValueError(f'Object {shape_id} has no {field}')
        return {'id': shape_id, field: shape[field]}
    raise ValueError(f'Unknown field: {field}')


def extract_pptx(source, out, slides=None, *, _emit_source_map=True):
    source, out = Path(source).resolve(), Path(out).resolve()
    if source.suffix.lower() != '.pptx':
        raise ValueError('Expected .pptx; convert legacy .ppt to a separate copy first')
    deck = Presentation(source)
    selected = selected_slides(slides, len(deck.slides))
    out.mkdir(parents=True, exist_ok=False)
    (out / 'media').mkdir()
    media = {}

    def image_info(image):
        blob = image.blob
        digest = hashlib.sha256(blob).hexdigest()
        if digest not in media:
            path = f'media/{digest}.{image.ext}'
            (out / path).write_bytes(blob)
            media[digest] = {'file': path, 'sha256': digest}
        return media[digest]

    def shape_info(shape, identity, reasons):
        item = {'id': identity, 'name': shape.name, 'type': str(shape.shape_type),
                'box_emu': [shape.left, shape.top, shape.width, shape.height],
                'rotation': shape.rotation, 'native_xml': shape._element.xml}
        item['transforms'] = [{**dict(e.attrib), 'children': [
            {'tag': local_name(child), 'attributes': dict(child.attrib)} for child in e]}
                             for e in shape._element.iter()
                              if local_name(e) == 'xfrm']
        if shape.has_text_frame:
            item['paragraphs'] = paragraphs(shape.text_frame)
        if shape.has_table:
            item['table'] = [[{'text': c.text, 'paragraphs': paragraphs(c.text_frame),
                              'merge_origin': c.is_merge_origin, 'covered': c.is_spanned,
                              'row_span': c.span_height, 'col_span': c.span_width}
                             for c in row.cells] for row in shape.table.rows]
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            reasons.add('group_coordinates_and_composition')
            item['children'] = [shape_info(child, f'{identity}/{child.shape_id}', reasons)
                                for child in shape.shapes]
        if local_name(shape._element) == 'pic':
            try:
                item['image'] = dict(image_info(shape.image))
                item['image']['crop'] = [shape.crop_left, shape.crop_top,
                                         shape.crop_right, shape.crop_bottom]
                reasons.add('picture_display_and_labels')
            except (AttributeError, KeyError, ValueError) as exc:
                item['image_error'] = str(exc)
                reasons.add('unresolved_picture')
        tags = {local_name(e) for e in shape._element.iter()}
        if shape.has_chart:
            reasons.add('chart')
        if tags & {'relIds', 'oleObj', 'oMath', 'oMathPara', 'videoFile', 'audioFile',
                   'AlternateContent', 'contentPart'}:
            reasons.add('complex_or_alternate_content')
        if tags & {'prstGeom', 'custGeom', 'cxnSp'}:
            reasons.add('geometry_may_encode_relationships')
        if not any(k in item for k in ('paragraphs', 'table', 'children', 'image')):
            reasons.add('object_requires_visual_or_xml_review')
        return item

    summary = []
    for number in selected:
        slide = deck.slides[number - 1]
        reasons = set()
        shapes = [shape_info(s, str(s.shape_id), reasons) for s in slide.shapes]
        inherited = []
        for label, part in [('layout', slide.slide_layout),
                            ('master', slide.slide_layout.slide_master)]:
            inherited.append({'kind': label, 'part': str(part.part.partname),
                              'shape_count': len(part.shapes),
                              'shapes': [shape_info(s, f'{label}/{s.shape_id}', reasons) for s in part.shapes],
                              'text': [s.text for s in part.shapes if s.has_text_frame],
                              'relationships': relations(part.part)})
        if any(x['shape_count'] for x in inherited):
            reasons.add('inherited_content_and_styles')
        rels = relations(slide.part)
        if any(r['external'] for r in rels):
            reasons.add('external_relationship')
        if any(local_name(e) == 'timing' for e in slide._element.iter()):
            reasons.add('animation_or_media_timing')
        if any(local_name(e) == 'bg' for e in slide._element.iter()):
            reasons.add('slide_background')
        if not shapes:
            reasons.add('empty_shape_tree_check_background')
        note_frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        data = {'page': number, 'hidden': slide._element.get('show') == '0',
                'shapes': shapes, 'inherited': inherited, 'relationships': rels,
                'speaker_notes': note_frame.text if note_frame is not None else None,
                'review_reasons': sorted(reasons)}
        name = f'slide_{number:03}.json'
        (out / name).write_text(json.dumps(data, ensure_ascii=False, indent=2) + '\n',
                               encoding='utf-8')
        text_name = f'slide_{number:03}.txt'
        (out / text_name).write_text(text_view(data), encoding='utf-8')
        summary.append({'page': number, 'file': name, 'hidden': data['hidden'],
                        'text_file': text_name,
                        'review_reasons': data['review_reasons']})
    manifest = {'source': str(source), 'source_sha256': hashlib.sha256(source.read_bytes()).hexdigest(),
                'total_slides': len(deck.slides), 'slide_size_emu': [deck.slide_width, deck.slide_height],
                'slides': summary, 'media': list(media.values()), 'visual_review': 'pending'}
    if _emit_source_map:
        spec = importlib.util.spec_from_file_location('mededu_source_map', Path(__file__).with_name('source_map.py'))
        source_map = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(source_map)
        bundle = out / f'.{source.stem}_source-map'
        source_map.extract_source_map(source, bundle)
        manifest['source_map'] = str(bundle)
    (out / 'manifest.json').write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + '\n',
                                      encoding='utf-8')
    return manifest


def main():
    sys.stdout.reconfigure(encoding='utf-8')
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', nargs='?')
    parser.add_argument('--out', help='New, non-existing work directory')
    parser.add_argument('--slides', help='1-based original slide ranges, e.g. 1-4,7')
    parser.add_argument('--inspect', help='Existing slide JSON; print only the chosen field')
    parser.add_argument('--shape', help='Object ID from the text view, including group path')
    parser.add_argument('--field', choices=['style', 'geometry', 'image', 'table', 'review', 'inherited', 'notes'])
    args = parser.parse_args()
    if args.inspect:
        if not args.field or args.source or args.out or args.slides:
            parser.error('--inspect requires --field and cannot be combined with extraction arguments')
        print(json.dumps(inspect_detail(args.inspect, args.field, args.shape), ensure_ascii=False, indent=2))
        return
    if not args.source or not args.out or args.field or args.shape:
        parser.error('Extraction requires source and --out; --field/--shape require --inspect')
    manifest = extract_pptx(args.source, args.out, args.slides)
    print(json.dumps({'manifest': str(Path(args.out).resolve() / 'manifest.json'),
                      'slides': len(manifest['slides']), 'media': len(manifest['media']),
                      'source_map': manifest['source_map'],
                      'visual_review': manifest['visual_review']}, ensure_ascii=False))


if __name__ == '__main__':
    main()
