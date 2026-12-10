"""Render reviewed study JSON through the restored HTML design to PDF and DOCX."""
import argparse
import base64
import hashlib
from html import escape
import io
import json
import mimetypes
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import unicodedata
import uuid

from PIL import Image

YELLOW = 'FFF8D9'
GREEN = 'E7F3E7'
COLORS = ('#285e70', '#285e70', '#327c73', '#327c73', '#786044', '#586895', '#456575')
SKILL = Path(__file__).resolve().parents[1]


def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def protect_sources(data, input_path, output, work):
    base = input_path.parent
    protected = {input_path.resolve()}
    for key in ('transcript', 'lecture'):
        protected.add((base / data[key]).resolve())
    for path in data.get('question_sources', []) + data.get('originals', []):
        protected.add((base / path).resolve())
    def collect(value):
        if isinstance(value, dict):
            for key, item in value.items():
                if key in ('source', 'path') and isinstance(item, str):
                    protected.add((base / item).resolve())
                collect(item)
        elif isinstance(value, list):
            for item in value:
                collect(item)
    collect(data)
    destinations = {output.with_suffix('.docx').resolve(), output.with_suffix('.pdf').resolve()}
    if destinations & protected or any(work.resolve() == path or work.resolve() in path.parents for path in protected):
        raise ValueError('Output or work directory overlaps an input/original source; choose a separate path')
    return protected


def source_evidence(ref, base, cache):
    if not isinstance(ref, dict) or not all(ref.get(k) for k in ('source', 'quote', 'locator')):
        raise ValueError('Evidence requires source, exact quote, and locator')
    path = (base / ref['source']).resolve()
    if path not in cache:
        cache[path] = path.read_text(encoding='utf-8-sig')
    if ref['quote'] not in cache[path]:
        raise ValueError(f'Evidence quote is absent from {path.name}: {ref["locator"]}')


def check_runs(runs, base, cache, context):
    if not isinstance(runs, list) or not runs:
        raise ValueError('runs must be a nonempty list')
    for run in runs:
        if not isinstance(run.get('text'), str) or not run['text'].strip():
            raise ValueError('Every run requires text')
        if '\n' in run['text'] or '\r' in run['text']:
            raise ValueError('Use separate paragraphs, not forced line breaks')
        for mark in run.get('evidence', []):
            source_evidence(mark, base, cache)
            if mark.get('kind') not in ('question', 'professor_exam'):
                raise ValueError('Evidence kind must be question or professor_exam')
            if not mark.get('match_reason'):
                raise ValueError('Highlighted content requires a semantic match_reason')
            source_path = (base / mark['source']).resolve()
            if mark['kind'] == 'question' and source_path not in context['questions']:
                raise ValueError('Yellow evidence must come from a declared past-question source')
            if mark['kind'] == 'professor_exam':
                if mark.get('explicit') is not True or not re.search(r'시험|출제|exam|test', mark['quote'], re.I):
                    raise ValueError('Green requires an explicit professor exam statement')
                if source_path != context['transcript'] or mark['quote'] not in context['pt1']:
                    raise ValueError('Green evidence must quote the professor from PART 1')


def validate(data, base):
    if not data.get('title') or not data.get('sections'):
        raise ValueError('title and sections are required')
    cache = {}
    # Validate the original transcript boundary before accepting the transformed input.
    from prepare_study import extract_pt2
    transcript_path = (base / data['transcript']).resolve()
    transcript = transcript_path.read_text(encoding='utf-8-sig')
    pt2 = extract_pt2(transcript)
    if not data.get('lecture'):
        raise ValueError('A corresponding lecture text source is required')
    (base / data['lecture']).read_text(encoding='utf-8-sig')
    context = {'questions': {(base / path).resolve() for path in data.get('question_sources', [])},
               'transcript': transcript_path, 'pt1': transcript[:-len(pt2)], 'pt2': pt2}
    original_paths = {transcript_path, (base / data['lecture']).resolve()}
    reference_paths = set()
    for reference in data.get('reference_sources', []):
        if not isinstance(reference, dict) or not all(isinstance(reference.get(key), str) and reference[key].strip() for key in ('path', 'title', 'url', 'locator')):
            raise ValueError('Reference sources require path, title, url, and locator')
        path = (base / reference['path']).resolve()
        cache[path] = path.read_text(encoding='utf-8-sig')
        reference_paths.add(path)
    grounding_paths = original_paths | reference_paths
    for correction in data.get('corrections', []):
        if not isinstance(correction, dict) or not all(isinstance(correction.get(key), str) and correction[key].strip() for key in ('source', 'locator', 'before', 'after', 'reason')) or not correction.get('grounding'):
            raise ValueError('Corrections require source, locator, before, after, reason, and grounding')
        if (base / correction['source']).resolve() not in original_paths:
            raise ValueError('Correction before must come from the transcript or lecture')
        source_evidence({'source': correction['source'], 'quote': correction['before'], 'locator': correction['locator']}, base, cache)
        for ref in correction['grounding']:
            source_evidence(ref, base, cache)
            if (base / ref['source']).resolve() not in grounding_paths:
                raise ValueError('Correction grounding must use a declared source')
    for key in ('keywords', 'key_summary'):
        if not data.get(key):
            raise ValueError(f'{key} must contain grounded entries')
        for entry in data[key]:
            check_runs(entry['runs'], base, cache, context)
            if not entry.get('grounding'):
                raise ValueError(f'{key} entry needs grounding')
            for ref in entry['grounding']:
                source_evidence(ref, base, cache)
                source_path = (base / ref['source']).resolve()
                if source_path not in grounding_paths or (source_path == transcript_path and ref['quote'] not in pt2):
                    raise ValueError('Keywords and summary must be grounded in PT2, lecture, or declared references')
    for section in data['sections']:
        if not section.get('title') or not section.get('blocks'):
            raise ValueError('Each section requires title and blocks')
        for block in section['blocks']:
            kind = block.get('type')
            if 'page_break_before' in block and not isinstance(block['page_break_before'], bool):
                raise ValueError('page_break_before must be true or false')
            if kind in ('paragraph', 'bullet', 'heading', 'blockquote', 'card', 'flow'):
                check_runs(block['runs'], base, cache, context)
            elif kind == 'table':
                rows = block['rows']
                if not rows or len(rows[0]) < 2 or len(rows[0]) > 4:
                    raise ValueError('Tables require 2 to 4 columns; split dense tables')
                if any(len(row) != len(rows[0]) for row in rows):
                    raise ValueError('Table rows must have equal column counts')
                for row in rows:
                    for cell in row:
                        check_runs(cell, base, cache, context)
            elif kind == 'image':
                if data.get('include_images', True) is False:
                    raise ValueError('Images are disabled when include_images is false')
                if not block.get('caption') or not block.get('alt') or not block.get('source'):
                    raise ValueError('Image requires caption, alt, and source')
                with Image.open(base / block['path']) as img:
                    img.verify()
                source_evidence(block['source'], base, cache)
            else:
                raise ValueError(f'Unsupported block type: {kind}')
    return cache


def html_runs(runs):
    parts = []
    for run in runs:
        text = escape(run['text'])
        if run.get('bold'):
            text = '<strong>' + text + '</strong>'
        kinds = {item['kind'] for item in run.get('evidence', [])}
        if kinds:
            color = YELLOW if 'question' in kinds else GREEN
            text = f'<span style="background:#{color}">{text}</span>'
            for kind, label, color in [('question', '[기출]', YELLOW), ('professor_exam', '[교수 시험 언급]', GREEN)]:
                if kind in kinds:
                    text += f' <span class="evidence-label" style="background:#{color}">{label}</span>'
        parts.append(text)
    return ''.join(parts)


def html_block(block, base, block_id):
    kind = block['type']
    attr = f'data-block="{block_id}" data-unit="{block_id}"'
    break_attr = ' data-page-break="before"' if block.get('page_break_before') else ''
    attr += break_attr
    if kind in ('paragraph', 'heading', 'bullet', 'blockquote', 'card', 'flow'):
        text = html_runs(block['runs'])
        if kind == 'bullet':
            return f'<ul {attr}><li>{text}</li></ul>'
        if kind in ('card', 'flow'):
            title = '<h4>' + escape(block['title']) + '</h4>' if block.get('title') else ''
            return f'<div class="{kind}" {attr}>{title}<p>{text}</p></div>'
        tag = {'paragraph': 'p', 'heading': 'h4', 'blockquote': 'blockquote'}[kind]
        return f'<{tag} {attr}>{text}</{tag}>'
    if kind == 'table':
        rows = []
        for index, row in enumerate(block['rows']):
            tag = 'th' if index == 0 else 'td'
            cells = ''.join(f'<{tag}>{html_runs(cell)}</{tag}>' for cell in row)
            rows.append(f'<tr data-row="{index}" data-unit="{block_id}-r{index}">{cells}</tr>')
        return f'<table data-block="{block_id}"{break_attr}><thead>{rows[0]}</thead><tbody>{"".join(rows[1:])}</tbody></table>'
    if kind == 'image':
        path = base / block['path']
        mime = mimetypes.guess_type(path.name)[0] or 'image/png'
        data = base64.b64encode(path.read_bytes()).decode('ascii')
        return f'<figure {attr}><img src="data:{mime};base64,{data}" alt="{escape(block["alt"], quote=True)}"><figcaption>{escape(block["caption"])}</figcaption></figure>'
    raise ValueError(f'Unsupported block type: {kind}')


def build_html(data, base):
    css = (SKILL / 'assets/study.css').read_text(encoding='utf-8')
    font = base64.b64encode((SKILL / 'assets/RIDIBatang-9.otf').read_bytes()).decode('ascii')
    script = (SKILL / 'scripts/paginate_study.js').read_text(encoding='utf-8')
    title = escape(data['title'])
    metadata = ' · '.join(escape(data[key]) for key in ('professor', 'date') if data.get(key))
    templates = []

    def sheet(chapter, heading, contents, cover=''):
        accent = COLORS[max(chapter - 1, 0) % len(COLORS)]
        heading = re.sub(r'^' + str(chapter) + r'\.\s+', '', heading) if chapter else heading
        return (f'<template data-chapter="{chapter}"><section class="sheet" data-chapter="{chapter}" style="--accent:{accent}">'
                f'<div class="running"><span>{title}</span><span>{metadata}</span></div>'
                f'{cover}'
                f'<div class="pagehead"><span class="num">{chapter:02}</span><div><h2>{escape(heading)}</h2></div></div>'
                f'<div class="content">{contents}</div>'
                f'<div class="footer"><span>{escape(heading)}</span><span class="page-number"></span></div></section></template>')

    contents = '<h4 data-block="keywords-title" data-unit="keywords-title">핵심 키워드</h4>'
    for index, item in enumerate(data['keywords']):
        contents += f'<p data-block="keyword-{index}" data-unit="keyword-{index}">{html_runs(item["runs"])}</p>'
    contents += '<h4 data-block="summary-title" data-unit="summary-title">핵심 정리</h4>'
    for index, item in enumerate(data['key_summary']):
        contents += f'<div class="card" data-block="summary-{index}" data-unit="summary-{index}"><p>{html_runs(item["runs"])}</p></div>'
    contents += f'<p data-block="legend" data-unit="legend"><span style="background:#{YELLOW}">[기출] 기출 대응 내용</span> · <span style="background:#{GREEN}">[교수 시험 언급] 명시적 시험 언급</span></p>'
    templates.append(sheet(0, '핵심 요약', contents, f'<div class="cover" data-block="cover" data-unit="cover">{metadata}<b>{title}</b></div>'))
    for index, section in enumerate(data['sections'], 1):
        contents = ''.join(html_block(block, base, f's{index}-b{number}') for number, block in enumerate(section['blocks']))
        templates.append(sheet(index, section['title'], contents))
    extra = (f'@font-face{{font-family:Ridi;src:url(data:font/otf;base64,{font}) format("opentype");font-weight:400;font-style:normal;font-display:block}}'
             '.evidence-label{font-size:8pt}.content{display:flow-root}thead{display:table-header-group}tr{break-inside:avoid}')
    return ('<!doctype html><html lang="ko"><head><meta charset="utf-8"><title>' + title + '</title><style>' + css + '</style><style>' + extra
            + '</style></head><body>' + ''.join(templates) + '<main id="pages"></main><script>' + script + '</script></body></html>')


def render_html_pdf(html, pdf, work):
    from playwright.sync_api import sync_playwright
    from fontTools.ttLib import TTFont
    with TTFont(SKILL / 'assets/RIDIBatang-9.otf') as bundled_font:
        font_characters = set(bundled_font.getBestCmap())
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=True)
        try:
            page = browser.new_page(viewport={'width': 1000, 'height': 1200})
            page.emulate_media(media='print')
            # All assets are embedded. The renderer must not fetch remote content.
            page.route('**/*', lambda route: route.abort() if route.request.url.startswith(('http:', 'https:')) else route.continue_())
            page.goto(html.resolve().as_uri(), wait_until='load')
            # Templates are inert, so ready alone does not request their font.
            page.evaluate('document.fonts.load("10.6pt Ridi")')
            page.evaluate('document.fonts.ready')
            page.evaluate('''Promise.all(Array.from(document.querySelectorAll('template')).flatMap(t => Array.from(t.content.querySelectorAll('img'))).map(async img => {
                const loaded = new Image(); loaded.src = img.src; await loaded.decode();
                img.width = loaded.naturalWidth; img.height = loaded.naturalHeight;
            }))''')
            if not page.evaluate('document.fonts.check("10.6pt Ridi")'):
                raise RuntimeError('Embedded Ridi font did not load')
            layout = page.evaluate('window.paginateStudy()')
            session = page.context.new_cdp_session(page)
            session.send('DOM.enable')
            session.send('CSS.enable')
            page.evaluate('''() => {let n = 0; document.querySelectorAll('#pages *').forEach(node => {
                if (Array.from(node.childNodes).some(child => child.nodeType === Node.TEXT_NODE && child.textContent.trim())) node.dataset.fontProbe = String(n++);
            });}''')
            # CDP includes descendant text in platform-font results.
            probe_text = page.evaluate('''() => Array.from(document.querySelectorAll('[data-font-probe]'), node => node.textContent)''')
            root = session.send('DOM.getDocument')['root']['nodeId']
            nodes = session.send('DOM.querySelectorAll', {'nodeId': root, 'selector': '[data-font-probe]'})['nodeIds']
            page.evaluate('(characters) => {window.studyFontCharacters = new Set(characters)}', list(font_characters))
            font_checks = []
            font_issues = []
            for index, node in enumerate(nodes):
                fonts = session.send('CSS.getPlatformFontsForNode', {'nodeId': node})['fonts']
                text = probe_text[index]
                missing = sorted({char for char in text if not char.isspace() and ord(char) not in font_characters})
                active = [font for font in fonts if font['glyphCount']]
                ridi = [font for font in active if font['isCustomFont'] and 'ridi' in font['familyName'].lower()]
                fallback = [font for font in active if font not in ridi]
                needs_ridi = any(not char.isspace() and ord(char) in font_characters for char in text)
                # Font fallback is allowed only for characters absent from the
                # bundled cmap. Ordinary Korean, Latin, and digits must use Ridi.
                allowed = bool(active) and (not needs_ridi or bool(ridi)) and (not fallback or bool(missing))
                if any(re.match(r'[A-Za-z0-9가-힣]', char) for char in missing):
                    allowed = False
                supported_fonts = []
                if fallback and missing and allowed and needs_ridi:
                    # Isolate supported characters while retaining each element's
                    # computed font, so a missing symbol cannot hide Latin/Hangul
                    # fallback elsewhere in this node's descendants.
                    page.evaluate('''(index) => {
                        const source = document.querySelector(`[data-font-probe="${index}"]`);
                        const clone = source.cloneNode(true);
                        const sources = [source, ...source.querySelectorAll('*')];
                        const clones = [clone, ...clone.querySelectorAll('*')];
                        clones.forEach((node, i) => {node.style.font = getComputedStyle(sources[i]).font; node.removeAttribute('data-font-probe')});
                        const walker = document.createTreeWalker(clone, NodeFilter.SHOW_TEXT);
                        while (walker.nextNode()) walker.currentNode.textContent = Array.from(walker.currentNode.textContent).filter(char => window.studyFontCharacters.has(char.codePointAt(0))).join('');
                        clone.dataset.supportedFontCheck = 'true';
                        clone.style.position = 'fixed'; clone.style.left = '0'; clone.style.top = '0';
                        clone.style.opacity = '1'; clone.style.visibility = 'visible';
                        document.body.append(clone);
                        clone.getBoundingClientRect();
                    }''', index)
                    page.evaluate('() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))')
                    probe = session.send('DOM.querySelector', {'nodeId': root, 'selector': '[data-supported-font-check]'})['nodeId']
                    supported_fonts = session.send('CSS.getPlatformFontsForNode', {'nodeId': probe})['fonts']
                    used = [font for font in supported_fonts if font['glyphCount']]
                    allowed = bool(used) and all(font['isCustomFont'] and 'ridi' in font['familyName'].lower() for font in used)
                    page.evaluate('document.querySelector("[data-supported-font-check]").remove()')
                font_checks.append({'node_id': node, 'fonts': fonts, 'unsupported_characters': missing,
                                    'supported_character_fonts': supported_fonts, 'verified': allowed})
                if not allowed:
                    font_issues.append(index)
            (work / 'font-checks.json').write_text(json.dumps(font_checks, ensure_ascii=False, indent=2), encoding='utf-8')
            if font_issues:
                raise RuntimeError('Study text font verification failed; inspect font-checks.json')
            layout['font_checks'] = font_checks
            layout['font_sha256'] = sha(SKILL / 'assets/RIDIBatang-9.otf')
            page.pdf(path=str(pdf), format='A4', print_background=True, prefer_css_page_size=True, display_header_footer=False)
            (work / 'paginated.html').write_text(page.content(), encoding='utf-8')
            (work / 'layout.json').write_text(json.dumps(layout, ensure_ascii=False, indent=2), encoding='utf-8')
        finally:
            browser.close()
    if not pdf.exists() or pdf.stat().st_size < 100:
        raise RuntimeError('Chromium did not produce a fresh PDF')
    return layout


def convert_docx(pdf, docx, work, data, base, layout):
    from pdf_to_docx import convert_study_docx
    return convert_study_docx(pdf, docx, work, data, base, layout)


def verify_pdf_text(pdf, layout):
    import fitz
    def normalized(text):
        return re.sub(r'\s+', '', unicodedata.normalize('NFC', text))
    issues = []
    with fitz.open(pdf) as document:
        if len(document) != len(layout['pages']):
            issues.append('PDF page count differs from measured content pages')
        for expected, page in zip(layout['pages'], document):
            actual = normalized(page.get_text())
            for unit in expected.get('text_units', []):
                if normalized(unit['text']) not in actual:
                    issues.append(f'page {expected["page"]}: PDF text differs from content unit {unit["id"]}')
    return issues


def publish_artifacts(pairs, work):
    """Stage on the destination volume and restore the prior pair on failure."""
    prepared = []
    published = []
    try:
        for fresh, target in pairs:
            temporary = target.with_name('.' + target.name + '.' + uuid.uuid4().hex + '.tmp')
            backup = work / ('previous-' + target.name) if target.exists() else None
            if backup:
                shutil.copyfile(target, backup)
            prepared.append((temporary, target, backup))
            shutil.copyfile(fresh, temporary)
        for temporary, target, backup in prepared:
            os.replace(temporary, target)
            published.append((target, backup))
    except Exception:
        for target, backup in reversed(published):
            if backup:
                restore = target.with_name('.' + target.name + '.' + uuid.uuid4().hex + '.restore')
                shutil.copyfile(backup, restore)
                os.replace(restore, target)
            else:
                # Keep an unpublished result, but remove its final filename.
                withdrawn = target.with_name('.' + target.name + '.' + uuid.uuid4().hex + '.unpublished')
                os.replace(target, withdrawn)
        raise
    finally:
        for temporary, _, _ in prepared:
            if temporary.exists():
                temporary.unlink()


def convert_pdf(docx, pdf, work, converter, soffice=None):
    conversion_dir = work / ('conversion-' + uuid.uuid4().hex)
    conversion_dir.mkdir()
    fresh_pdf = conversion_dir / (docx.stem + '.pdf')
    if converter == 'word':
        if os.name != 'nt':
            raise RuntimeError('Word conversion requires Windows')
        command = [sys.executable, str(SKILL / 'scripts/word_to_pdf.py'), str(docx), str(fresh_pdf)]
    else:
        executable = soffice or shutil.which('soffice')
        if not executable:
            raise RuntimeError('LibreOffice is missing; supply --soffice or choose --converter word')
        profile = (work / ('lo-profile-' + uuid.uuid4().hex)).resolve()
        command = [str(executable), '-env:UserInstallation=' + profile.as_uri(), '--headless', '--convert-to', 'pdf', '--outdir', str(conversion_dir), str(docx)]
    result = subprocess.run(command, capture_output=True, text=True, timeout=180, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    (work / 'conversion.log').write_text(result.stdout + '\n' + result.stderr, encoding='utf-8')
    if result.returncode or not fresh_pdf.exists() or fresh_pdf.stat().st_size < 100:
        raise RuntimeError('DOCX to PDF conversion failed; inspect conversion.log. DOCX remains available.')
    shutil.copyfile(fresh_pdf, pdf)


def inspect_pdf(pdf, work, font_family='RIDIBatang', font_proof=None):
    import fitz
    from fontTools.ttLib import TTFont, TTLibError
    issues = []
    fonts = set()
    page_reports = []
    embedded_names = {}
    with fitz.open(pdf) as document:
        for index, page in enumerate(document):
            page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5)).save(work / f'page-{index + 1}.png')
            words = page.get_text('words')
            if not words and not page.get_images():
                issues.append(f'page {index + 1}: blank page')
            for word in words:
                if word[0] < 35 or word[2] > page.rect.width - 35 or word[1] < 20 or word[3] > page.rect.height - 20:
                    issues.append(f'page {index + 1}: text outside safe page area')
                    break
            page_fonts = sorted({font[3] for font in page.get_fonts()})
            fonts.update(page_fonts)
            for font in page.get_fonts():
                if font[0] in embedded_names:
                    continue
                blob = document.extract_font(font[0])[3]
                names = []
                if blob and font[2] != 'Type3':
                    try:
                        with TTFont(io.BytesIO(blob)) as embedded:
                            names = sorted({name.toUnicode() for name in embedded['name'].names if name.nameID in (1, 4, 6)})
                    except (KeyError, ValueError, TTLibError):
                        # Some PDF font programs are not OpenType. Their visible
                        # names still participate in the normal substitution check.
                        names = []
                embedded_names[font[0]] = {'pdf_name': font[3], 'program_names': names}
            text = page.get_text()
            if '\ufffd' in text:
                issues.append(f'page {index + 1}: replacement character in extracted text')
            page_reports.append({'page': index + 1, 'text_characters': len(text), 'fonts': page_fonts,
                                 'images': len(page.get_images()), 'width_pt': page.rect.width, 'height_pt': page.rect.height})
        pages = len(document)
    normalized = re.sub(r'[^a-z0-9]', '', font_family.lower())
    # Chromium can embed CFF fonts as Type3 with anonymous PDF names. In that case
    # use the actual per-node platform-font records, not only a CSS declaration.
    actual_fonts = [font for item in (font_proof or []) for font in item['fonts'] if font['glyphCount']]
    custom_proven = bool(actual_fonts) and all(item.get('verified') is True for item in font_proof)
    expected_names = [font for font in fonts]
    expected_names.extend(name for item in embedded_names.values() for name in item['program_names'])
    known_font = any(normalized in re.sub(r'[^a-z0-9]', '', font.lower()) for font in expected_names)
    if normalized == 'ridibatang':
        known_font = known_font or any('studyridi9' in name.lower() for name in expected_names)
    if not custom_proven and not known_font:
        issues.append(f'{font_family} font not found in PDF; check font substitution')
    return {'pages': pages, 'fonts': sorted(fonts), 'embedded_font_names': list(embedded_names.values()), 'page_checks': page_reports, 'issues': issues, 'visual_review': 'pending', 'semantic_review': 'pending'}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', type=Path)
    parser.add_argument('--output', type=Path, required=True, help='Output path without extension')
    parser.add_argument('--work-dir', type=Path, required=True)
    parser.add_argument('--converter', choices=('word', 'libreoffice'), help='Optional DOCX re-render for QA; never replaces the HTML PDF')
    parser.add_argument('--soffice', type=Path)
    parser.add_argument('--overwrite', action='store_true')
    args = parser.parse_args()
    args.input, args.output, args.work_dir = args.input.resolve(), args.output.resolve(), args.work_dir.resolve()
    docx, pdf = args.output.with_suffix('.docx'), args.output.with_suffix('.pdf')
    if not args.overwrite and (docx.exists() or pdf.exists()):
        parser.error('Output exists; --overwrite requires a user-requested revision')
    data = json.loads(args.input.read_text(encoding='utf-8-sig'))
    protected = protect_sources(data, args.input, args.output, args.work_dir)
    source_hashes = {str(path): sha(path) for path in sorted(protected)}
    validate(data, args.input.parent)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.work_dir.mkdir(parents=True, exist_ok=True)
    run_dir = args.work_dir / ('run-' + uuid.uuid4().hex)
    run_dir.mkdir()
    report_path = args.work_dir / 'qc.json'
    report = {'status': 'running', 'run_dir': str(run_dir), 'input_sha256': sha(args.input),
              'source_sha256': source_hashes,
              'visual_review': 'pending', 'semantic_review': 'pending', 'drive_upload': 'not_attempted'}
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    try:
        html = run_dir / 'study.html'
        fresh_pdf, fresh_docx = run_dir / 'study.pdf', run_dir / 'study.docx'
        html.write_text(build_html(data, args.input.parent), encoding='utf-8')
        layout = render_html_pdf(html, fresh_pdf, run_dir)
        report['layout_warnings'] = layout.get('warnings', [])
        report.update(inspect_pdf(fresh_pdf, run_dir, font_proof=layout.get('font_checks')))
        report['issues'].extend(verify_pdf_text(fresh_pdf, layout))
        if report['pages'] != len(layout['pages']):
            report['issues'].append('Printed PDF page count differs from measured HTML sheets')
        if report['issues']:
            raise RuntimeError('PDF automatic checks failed; inspect qc.json and page PNGs')
        report['docx_conversion'] = convert_docx(fresh_pdf, fresh_docx, run_dir, data, args.input.parent, layout)
        if not fresh_docx.exists() or fresh_docx.stat().st_size < 100:
            raise RuntimeError('DOCX conversion did not produce a fresh editable file')
        report['docx_render_review'] = 'pending'
        if args.converter:
            qa_dir = run_dir / 'docx-qa'
            qa_dir.mkdir()
            qa_pdf = qa_dir / 'docx-render.pdf'
            convert_pdf(fresh_docx, qa_pdf, qa_dir, args.converter, args.soffice)
            report['docx_qa'] = inspect_pdf(qa_pdf, qa_dir)
            report['docx_qa']['issues'].extend(verify_pdf_text(qa_pdf, layout))
            if report['docx_qa']['pages'] != len(layout['pages']):
                report['docx_qa']['issues'].append('DOCX re-render page count differs from measured study pages')
            from font_support import audit_word_pdf_fonts
            report['docx_qa']['font_audit'] = audit_word_pdf_fonts(qa_pdf)
            if not report['docx_qa']['font_audit']['verified']:
                report['docx_qa']['issues'].append('DOCX PDF has unsupported ordinary-text font substitution')
            if report['docx_qa']['issues']:
                report['issues'].extend('DOCX QA: ' + issue for issue in report['docx_qa']['issues'])
                raise RuntimeError('DOCX re-render checks failed; inspect separate QA pages')
        # Only publish after both fresh artifacts pass automatic checks.
        if any(sha(path) != digest for path, digest in source_hashes.items()):
            raise RuntimeError('An input source changed during rendering; outputs were not published')
        publish_artifacts([(fresh_pdf, pdf), (fresh_docx, docx)], run_dir)
        report.update({'status': 'automatic_checks_passed', 'docx_sha256': sha(docx), 'pdf_sha256': sha(pdf),
                       'layout_path': str(run_dir / 'layout.json'), 'pdf': str(pdf), 'docx': str(docx)})
    except Exception as error:
        report.update({'status': 'failed', 'error_type': type(error).__name__})
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
        raise
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps(report, ensure_ascii=False))
    return 2 if report['issues'] else 0


if __name__ == '__main__':
    raise SystemExit(main())
