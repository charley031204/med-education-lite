"""Merge reviewed same-YAMA lecture groups without changing source pages."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import shutil
import tempfile
import uuid

import fitz
from pypdf import PdfWriter


def sha(path):
    digest = hashlib.sha256()
    with Path(path).open('rb') as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(block)
    return digest.hexdigest()


def input_hashes(paths):
    result = {}
    for path in paths:
        try:
            result[str(path)] = sha(path)
        except OSError:
            result[str(path)] = None
    return result


def same_path(left, right):
    return left == right or (left.exists() and right.exists() and left.samefile(right))


def overlaps(left, right):
    return same_path(left, right) or left in right.parents or right in left.parents


def required_text(data, key):
    value = data.get(key)
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f'{key} must be a nonempty string')
    return value


def validate_manifest(data, manifest, work, overwrite=False):
    """Resolve all paths and reject conflicts before writing any file."""
    if not isinstance(data, dict) or not isinstance(data.get('groups'), list) or not data['groups']:
        raise ValueError('groups must be a nonempty list')
    base = manifest.parent
    protected = {manifest}
    originals = data.get('originals', [])
    if not isinstance(originals, list) or any(not isinstance(path, str) or not path.strip() for path in originals):
        raise ValueError('originals must be a list of file paths')
    protected.update((base / path).resolve() for path in originals)
    groups, group_ids = [], set()
    for item in data['groups']:
        if not isinstance(item, dict):
            raise ValueError('Each group must be an object')
        group_id = required_text(item, 'group_id')
        if group_id in group_ids:
            raise ValueError(f'Duplicate group_id: {group_id}')
        group_ids.add(group_id)
        yama = (base / required_text(item, 'yama')).resolve()
        output = (base / required_text(item, 'output')).resolve()
        if output.suffix.lower() != '.pdf':
            raise ValueError('Every group output must have a .pdf extension')
        group = {'group_id': group_id, 'yama': yama,
                 'grouping_basis': required_text(item, 'grouping_basis'),
                 'output': output, 'lectures': []}
        if not isinstance(item.get('lectures'), list) or not item['lectures']:
            raise ValueError('lectures must be a nonempty ordered list')
        protected.add(yama)
        for lecture in item['lectures']:
            if not isinstance(lecture, dict):
                raise ValueError('Each lecture must be an object')
            pdf = (base / required_text(lecture, 'pdf')).resolve()
            group['lectures'].append({'title': required_text(lecture, 'title'), 'pdf': pdf})
            protected.add(pdf)
        groups.append(group)
    outputs = [group['output'] for group in groups]
    qc = (work / 'qc.json').resolve()
    for index, output in enumerate(outputs):
        if any(overlaps(output, path) for path in protected):
            raise ValueError('Output overlaps an input or original source')
        if any(overlaps(output, other) for other in outputs[:index]):
            raise ValueError('Group output paths overlap')
        if overlaps(output, work) or overlaps(output, qc):
            raise ValueError('Output and work paths overlap')
        if output.exists() and not output.is_file():
            raise ValueError('Output path is not a file')
        if output.exists() and not overwrite:
            raise ValueError('Output exists; use --overwrite for a requested revision')
    if any(overlaps(work, path) or overlaps(qc, path) for path in protected):
        raise ValueError('Work directory overlaps an input or original source')
    if work.exists() and not work.is_dir():
        raise ValueError('Work path is not a directory')
    if qc.exists() and not qc.is_file():
        raise ValueError('QC path is not a file')
    if qc.exists() and not overwrite:
        raise ValueError('qc.json exists; choose a new work directory or use --overwrite')
    for path in protected:
        if not path.is_file():
            raise ValueError(f'Input or original source is not a file: {path}')
    return groups, sorted(protected, key=str)


def merge_pdf(lectures, target):
    """Append PDF objects and add only the reviewed lecture bookmarks."""
    with PdfWriter() as writer:
        for lecture in lectures:
            with fitz.open(lecture['pdf']) as source:
                if source.needs_pass or not len(source):
                    raise ValueError(f'Lecture PDF is encrypted or empty: {lecture["pdf"]}')
            writer.append(str(lecture['pdf']), import_outline=False, outline_item=lecture['title'])
        with target.open('xb') as stream:
            writer.write(stream)


def verify_pdf(target, lectures, render_dir):
    """Compare every copied page to its source, including rendered pixels."""
    render_dir.mkdir()
    checks, expected_toc, offset = [], [], 0
    issues = []
    with fitz.open(target) as merged:
        for lecture in lectures:
            expected_toc.append([1, lecture['title'], offset + 1])
            with fitz.open(lecture['pdf']) as source:
                for source_index, source_page in enumerate(source):
                    merged_index = offset + source_index
                    if merged_index >= len(merged):
                        issues.append('Merged PDF has fewer pages than its components')
                        break
                    page = merged[merged_index]
                    source_text = source_page.get_text()
                    merged_text = page.get_text()
                    size_equal = (source_page.rect == page.rect
                                  and source_page.mediabox == page.mediabox
                                  and source_page.cropbox == page.cropbox
                                  and source_page.rotation == page.rotation)
                    source_pixels = source_page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), colorspace=fitz.csRGB, alpha=False)
                    merged_pixels = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), colorspace=fitz.csRGB, alpha=False)
                    source_digest = hashlib.sha256(source_pixels.samples).hexdigest()
                    merged_digest = hashlib.sha256(merged_pixels.samples).hexdigest()
                    pixels_equal = ((source_pixels.width, source_pixels.height, source_pixels.n)
                                    == (merged_pixels.width, merged_pixels.height, merged_pixels.n)
                                    and source_digest == merged_digest)
                    merged_pixels.save(render_dir / f'page-{merged_index + 1:04d}.png')
                    check = {'page': merged_index + 1, 'component': str(lecture['pdf']),
                             'component_page': source_index + 1, 'text_equal': source_text == merged_text,
                             'size_equal': size_equal, 'pixels_equal': pixels_equal,
                             'source_pixels_sha256': source_digest, 'merged_pixels_sha256': merged_digest}
                    checks.append(check)
                    for key in ('text_equal', 'size_equal', 'pixels_equal'):
                        if not check[key]:
                            issues.append(f'Page {merged_index + 1}: {key} failed')
                offset += len(source)
        if len(merged) != offset:
            issues.append(f'Page count differs: expected {offset}, got {len(merged)}')
        toc = merged.get_toc()
        if toc != expected_toc:
            issues.append('Lecture bookmark titles or start pages differ')
        return {'pages': len(merged), 'expected_pages': offset, 'bookmarks': toc,
                'expected_bookmarks': expected_toc, 'page_checks': checks,
                'render_scale': 1.5, 'render_dir': str(render_dir), 'issues': issues}


def run(manifest, work, overwrite=False):
    manifest, work = Path(manifest).resolve(), Path(work).resolve()
    manifest_bytes = manifest.read_bytes()
    data = json.loads(manifest_bytes.decode('utf-8-sig'))
    groups, protected = validate_manifest(data, manifest, work, overwrite)
    before = {str(path): sha(path) for path in protected}
    if before[str(manifest)] != hashlib.sha256(manifest_bytes).hexdigest():
        raise ValueError('Manifest changed while it was being read; run again')
    previous = {str(group['output']): sha(group['output']) if group['output'].exists() else None
                for group in groups}
    work.mkdir(parents=True, exist_ok=True)
    staging = work / ('merge-' + uuid.uuid4().hex)
    staging.mkdir()
    report = {'status': 'failed', 'manifest': str(manifest), 'groups': [],
              'inputs_sha256_before': before, 'issues': [],
              'grouping_review': 'provided_in_manifest_not_semantically_verified',
              'visual_review': 'pending', 'semantic_review': 'pending'}
    publication = []
    try:
        for index, group in enumerate(groups):
            target = staging / f'group-{index + 1:03d}.pdf'
            entry = {'group_id': group['group_id'], 'yama': str(group['yama']),
                     'grouping_basis': group['grouping_basis'], 'output': str(group['output']),
                     'staged_pdf': str(target), 'published': False}
            report['groups'].append(entry)
            merge_pdf(group['lectures'], target)
            entry.update(verify_pdf(target, group['lectures'], staging / f'group-{index + 1:03d}-pages'))
            entry['pdf_sha256'] = sha(target)
            if entry['issues']:
                raise ValueError(f'Group {group["group_id"]} failed PDF preservation checks')
        if before != {str(path): sha(path) for path in protected}:
            raise ValueError('An input changed during merging; regenerate from the current components')
        # Prepare every verified output on its destination filesystem before replacing any output.
        for index, (group, entry) in enumerate(zip(groups, report['groups'])):
            output = group['output']
            output.parent.mkdir(parents=True, exist_ok=True)
            backup = None
            if previous[str(output)] is not None:
                backup = staging / f'previous-output-{index + 1:03d}.pdf'
                shutil.copyfile(output, backup)
                if sha(backup) != previous[str(output)]:
                    raise ValueError('An existing output changed during merging; run again')
            entry['previous_pdf_sha256'] = previous[str(output)]
            entry['previous_pdf_backup'] = str(backup) if backup else None
            with tempfile.NamedTemporaryFile(prefix=f'.{output.stem}-', suffix='.pdf', dir=output.parent, delete=False) as stream:
                candidate = Path(stream.name)
            publication.append({'output': output, 'candidate': candidate, 'backup': backup, 'entry': entry})
            shutil.copyfile(entry['staged_pdf'], candidate)
            if sha(candidate) != entry['pdf_sha256']:
                raise ValueError('Output copy differs from its verified PDF')
        # Recheck conflicts before publication in case paths changed during rendering.
        validate_manifest(data, manifest, work, overwrite)
        if before != {str(path): sha(path) for path in protected}:
            raise ValueError('An input changed before publication; regenerate from the current components')
        for item in publication:
            output = item['output']
            current = sha(output) if output.exists() else None
            if current != previous[str(output)]:
                raise ValueError('An output changed before publication; run again')
            os.replace(item['candidate'], output)
            item['entry']['published'] = True
        after = input_hashes(protected)
        if before != after:
            raise ValueError('An input changed during publication; regenerate from the current components')
        report['status'] = 'passed'
    except Exception as error:
        report['issues'].append(str(error))
        for item in reversed(publication):
            if not item['entry']['published']:
                continue
            try:
                if sha(item['output']) != item['entry']['pdf_sha256']:
                    raise ValueError('Published output changed externally; automatic restoration stopped')
                if item['backup'] is not None:
                    shutil.copyfile(item['backup'], item['candidate'])
                    if sha(item['candidate']) != previous[str(item['output'])]:
                        raise ValueError('Restoration copy differs from the previous output')
                    os.replace(item['candidate'], item['output'])
                else:
                    # Retain this run's new PDF without leaving a partly published final set.
                    os.replace(item['output'], item['candidate'])
                item['entry']['published'] = False
                item['entry']['publication_rolled_back'] = True
            except Exception as restore_error:
                report['issues'].append(f'Could not restore {item["output"]}: {restore_error}')
        after = input_hashes(protected)
    report['inputs_sha256_after'] = after
    report['inputs_unchanged'] = before == after
    if not report['inputs_unchanged']:
        report['status'] = 'failed'
        report['issues'].append('Input hashes changed during this run')
    (work / 'qc.json').write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('manifest', type=Path, help='Reviewed groups JSON; paths are relative to this file')
    parser.add_argument('--work-dir', type=Path, required=True)
    parser.add_argument('--overwrite', action='store_true')
    args = parser.parse_args()
    try:
        report = run(args.manifest, args.work_dir, args.overwrite)
    except (ValueError, OSError) as error:
        parser.error(str(error))
    print(json.dumps(report, ensure_ascii=False))
    return 0 if report['status'] == 'passed' else 2


if __name__ == '__main__':
    raise SystemExit(main())
