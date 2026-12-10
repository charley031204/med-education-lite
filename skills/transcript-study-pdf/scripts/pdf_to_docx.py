"""Recover editable study text from PDF, with reviewed-data recovery after a failed gate."""
from collections import Counter
import hashlib
import json
from pathlib import Path
import re
import shutil
import uuid
from zipfile import ZipFile

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from lxml import etree
from PIL import Image

COLORS = ('285E70', '285E70', '327C73', '327C73', '786044', '586895', '456575')
INK = '263941'
STRONG = '1C4652'
YELLOW, GREEN = 'FFF8D9', 'E7F3E7'
WIDTH_MM = 176
LABELS = [('question', ' [기출]', YELLOW), ('professor_exam', ' [교수 시험 언급]', GREEN)]
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}


def _sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def _runs_text(runs):
    parts = []
    for run in runs:
        parts.append(run['text'])
        kinds = {item['kind'] for item in run.get('evidence', [])}
        parts.extend(label for kind, label, _ in LABELS if kind in kinds)
    return ''.join(parts)


def _units(data):
    units = {'cover': {'type': 'cover'}, 'keywords-title': {'type': 'label', 'text': '핵심 키워드'},
             'summary-title': {'type': 'label', 'text': '핵심 정리'}, 'legend': {'type': 'legend'}}
    for key, entries in [('keyword', data['keywords']), ('summary', data['key_summary'])]:
        for index, entry in enumerate(entries):
            units[f'{key}-{index}'] = {'type': 'card' if key == 'summary' else 'paragraph', 'runs': entry['runs']}
    for section_index, section in enumerate(data['sections'], 1):
        for index, block in enumerate(section['blocks']):
            units[f's{section_index}-b{index}'] = block
    return units


def validate_layout(data, layout):
    """Require every reviewed unit and table body row exactly once before recovery."""
    units = _units(data)
    seen, rows_seen, rows_order, unit_order = Counter(), {}, {}, []
    pages = layout.get('pages', [])
    if not pages or layout.get('issues'):
        raise ValueError('DOCX recovery requires confirmed HTML page membership')
    for index, page in enumerate(pages, 1):
        if page.get('page') != index or not page.get('blocks'):
            raise ValueError('Layout pages must be consecutive, nonempty, and one-based')
        section_index = page.get('section_index')
        chapter = page.get('chapter')
        if chapter != (0 if section_index is None else section_index + 1):
            raise ValueError('Layout chapter and section_index disagree')
        expected_title = '핵심 요약' if section_index is None else re.sub(
            '^' + str(chapter) + r'\.\s+', '', data['sections'][section_index]['title'])
        if page.get('title') != expected_title:
            raise ValueError('Layout title differs from reviewed data')
        for entry in page['blocks']:
            block_id = entry['id']
            if block_id not in units:
                raise ValueError(f'Unknown layout block: {block_id}')
            if block_id.startswith('s') and re.match(r'^s\d+-b\d+$', block_id):
                if not block_id.startswith(f's{chapter}-'):
                    raise ValueError(f'Layout block belongs to another section: {block_id}')
            elif chapter != 0:
                raise ValueError(f'Summary block is outside summary pages: {block_id}')
            block = units[block_id]
            seen[block_id] += 1
            if not unit_order or unit_order[-1] != block_id:
                unit_order.append(block_id)
            if block['type'] == 'table':
                rows = entry.get('rows')
                if not rows or rows[0] != 0 or len(rows) != len(set(rows)):
                    raise ValueError(f'Table fragment requires a single first header row: {block_id}')
                if any(not isinstance(row, int) or row < 0 or row >= len(block['rows']) for row in rows):
                    raise ValueError(f'Table fragment row is out of range: {block_id}')
                rows_seen.setdefault(block_id, Counter()).update(row for row in rows if row != 0)
                rows_order.setdefault(block_id, []).extend(row for row in rows if row != 0)
    if set(seen) != set(units):
        raise ValueError('Layout omits reviewed blocks: ' + ', '.join(sorted(set(units) - set(seen))))
    for block_id, block in units.items():
        if block['type'] == 'table':
            if rows_seen.get(block_id, Counter()) != Counter(range(1, len(block['rows']))):
                raise ValueError(f'Layout omits or duplicates table body rows: {block_id}')
            if rows_order[block_id] != list(range(1, len(block['rows']))):
                raise ValueError(f'Layout changes the order of table body rows: {block_id}')
        elif seen[block_id] != 1:
            raise ValueError(f'Layout duplicates a reviewed block: {block_id}')
    expected_order = (['cover', 'keywords-title'] + [f'keyword-{i}' for i in range(len(data['keywords']))]
                      + ['summary-title'] + [f'summary-{i}' for i in range(len(data['key_summary']))] + ['legend'])
    expected_order += [f's{s}-b{b}' for s, section in enumerate(data['sections'], 1)
                       for b in range(len(section['blocks']))]
    if unit_order != expected_order:
        raise ValueError('Layout changes the reviewed content order')
    return units


def _element(parent, tag, **attrs):
    node = OxmlElement('w:' + tag)
    for key, value in attrs.items():
        node.set(qn('w:' + key), str(value))
    parent.append(node)
    return node


def _font(run, family, size=None, color=INK):
    run.font.name = family
    fonts = run._element.get_or_add_rPr().get_or_add_rFonts()
    for attr in list(fonts.attrib):
        if 'theme' in attr.lower():
            del fonts.attrib[attr]
    for attr in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
        fonts.set(qn('w:' + attr), family)
    if size is not None:
        run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)


def _add_runs(paragraph, runs, family, size=None, color=INK, force_bold=False):
    for item in runs:
        run = paragraph.add_run(item['text'])
        _font(run, family, size, color if color == 'FFFFFF' else STRONG if item.get('bold') else color)
        run.bold = force_bold or bool(item.get('bold'))
        run.italic = bool(item.get('italic'))
        kinds = {e['kind'] for e in item.get('evidence', [])}
        if kinds:
            _element(run._element.get_or_add_rPr(), 'shd', fill=YELLOW if 'question' in kinds else GREEN, val='clear')
        for kind, label, shading in LABELS:
            if kind in kinds:
                label_run = paragraph.add_run(label)
                _font(label_run, family, 8, INK)
                _element(label_run._element.get_or_add_rPr(), 'shd', fill=shading, val='clear')


def _border(paragraph, side, color, size, space=0):
    ppr = paragraph._p.get_or_add_pPr()
    borders = ppr.find(qn('w:pBdr'))
    if borders is None:
        borders = _element(ppr, 'pBdr')
    _element(borders, side, val='single', sz=size, color=color, space=space)


def _paragraph(paragraph, before=0, after=6, spacing=1.65, keep=False, font_size=10.6):
    fmt = paragraph.paragraph_format
    fmt.space_before, fmt.space_after = Pt(before), Pt(after)
    fmt.line_spacing = Pt(font_size * spacing)
    fmt.keep_with_next = keep
    fmt.keep_together = True
    fmt.widow_control = True
    # Word's default Asian grid can add line height that the HTML does not have.
    _element(paragraph._p.get_or_add_pPr(), 'snapToGrid', val=0)
    return paragraph


def _header_footer(document, data, family):
    page = document.sections[0]
    page.page_width, page.page_height = Mm(210), Mm(297)
    page.top_margin, page.bottom_margin = Mm(27), Mm(21)
    page.left_margin = page.right_margin = Mm(17)
    page.header_distance, page.footer_distance = Mm(15), Mm(10)
    meta = ' · '.join(str(data[key]) for key in ('professor', 'date') if data.get(key))
    page.header.paragraphs[0].style = document.styles['Normal']
    header = _paragraph(page.header.paragraphs[0], after=6, spacing=1.65, font_size=8)
    header.paragraph_format.tab_stops.add_tab_stop(Mm(WIDTH_MM), WD_TAB_ALIGNMENT.RIGHT)
    for text in [data['title'], '\t', meta]:
        _font(header.add_run(text), family, 8, '72818A')
    _border(header, 'bottom', 'D6DFE1', 6, 5)
    return meta


def _footer(document, section, title, family):
    section.footer.is_linked_to_previous = False
    section.footer.paragraphs[0].style = document.styles['Normal']
    footer = _paragraph(section.footer.paragraphs[0], before=6, after=0, spacing=1.65, font_size=8)
    footer.paragraph_format.tab_stops.add_tab_stop(Mm(WIDTH_MM), WD_TAB_ALIGNMENT.RIGHT)
    _font(footer.add_run(title + '\t'), family, 8, '71838B')
    for instruction, result in [('PAGE \\# "00"', '01'), ('NUMPAGES', '1')]:
        if instruction == 'NUMPAGES':
            _font(footer.add_run(' / '), family, 8, '71838B')
        field = _element(footer._p, 'fldSimple', instr=instruction)
        run = _element(field, 'r')
        rpr = _element(run, 'rPr')
        _element(rpr, 'rFonts', ascii=family, hAnsi=family, eastAsia=family, cs=family)
        _element(rpr, 'sz', val=16)
        _element(rpr, 'color', val='71838B')
        _element(run, 't').text = result
    _border(footer, 'top', 'D6DFE1', 6, 5)


def _heading(document, page, family, new_page, accent):
    p = _paragraph(document.add_paragraph(), after=19, spacing=1.15, keep=True, font_size=28)
    p.paragraph_format.page_break_before = new_page
    p.paragraph_format.left_indent = Mm(15.2)
    p.paragraph_format.first_line_indent = Mm(-15.2)
    p.paragraph_format.tab_stops.add_tab_stop(Mm(15.2))
    number = p.add_run(f'{page["chapter"]:02}')
    _font(number, family, 28, accent)
    number.bold = True
    _font(p.add_run('\t'), family, 20)
    title = p.add_run(page['title'])
    _font(title, family, 20, '213B45')
    title.bold = True
    _border(p, 'bottom', accent, 12, 10)


def _table(document, block, row_indices, family, accent):
    columns = len(block['rows'][0])
    widths = [WIDTH_MM * .21] + [WIDTH_MM * .79 / (columns - 1)] * (columns - 1)
    table = document.add_table(rows=0, cols=columns)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for col, width in zip(table.columns, widths):
        col.width = Mm(width)
    props = table._tbl.tblPr
    width_element = props.find(qn('w:tblW'))
    if width_element is None:
        width_element = _element(props, 'tblW')
    width_element.set(qn('w:w'), str(int(Mm(WIDTH_MM).twips)))
    width_element.set(qn('w:type'), 'dxa')
    borders = _element(props, 'tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        _element(borders, side, val='nil')
    margins = _element(props, 'tblCellMar')
    for side in ('top', 'bottom', 'left', 'right'):
        _element(margins, side, w=135, type='dxa')
    for position, row_index in enumerate(row_indices):
        row = table.add_row()
        _element(row._tr.get_or_add_trPr(), 'cantSplit')
        if row_index == 0:
            _element(row._tr.get_or_add_trPr(), 'tblHeader')
        for cell, runs, width in zip(row.cells, block['rows'][row_index], widths):
            cell.width = Mm(width)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            props = cell._tc.get_or_add_tcPr()
            fill = accent if row_index == 0 else 'F0F5F6' if row_index % 2 == 0 else 'FAFCFC'
            _element(props, 'shd', val='clear', fill=fill)
            borders = _element(props, 'tcBorders')
            _element(borders, 'bottom', val='single', sz=6, color='DBE3E5')
            p = _paragraph(cell.paragraphs[0], after=0, spacing=1.6, keep=position == 0, font_size=9.3)
            _add_runs(p, runs, family, 9.3, 'FFFFFF' if row_index == 0 else INK, row_index == 0)
    spacer = _paragraph(document.add_paragraph(), after=5, spacing=1.0)
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.line_spacing = Pt(1)
    _font(spacer.add_run(''), family, 1)


def _block(document, block, entry, data, meta, family, accent):
    kind = block['type']
    if kind == 'cover':
        p = _paragraph(document.add_paragraph(), after=4, spacing=1.65, keep=True, font_size=10)
        _font(p.add_run(meta), family, 10, '536B73')
        p = _paragraph(document.add_paragraph(), after=4, spacing=1.4, keep=True, font_size=22)
        r = p.add_run(data['title'])
        _font(r, family, 22, '203F49')
        r.bold = True
        p.paragraph_format.space_after = Pt(12)
    elif kind == 'legend':
        p = _paragraph(document.add_paragraph(), after=6)
        for index, (text, color) in enumerate([('[기출] 기출 대응 내용', YELLOW), ('[교수 시험 언급] 명시적 시험 언급', GREEN)]):
            if index:
                _font(p.add_run(' · '), family, 9)
            r = p.add_run(text)
            _font(r, family, 9)
            _element(r._element.get_or_add_rPr(), 'shd', val='clear', fill=color)
    elif kind == 'table':
        _table(document, block, entry['rows'], family, accent)
    elif kind == 'image':
        p = _paragraph(document.add_paragraph(), before=9, after=4, spacing=1, keep=True)
        # Inline pictures need their intrinsic height; exact text line height clips them.
        p.paragraph_format.line_spacing = 1
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        image_path = data['_image_base'] / block['path']
        with Image.open(image_path) as img:
            width = min(WIDTH_MM, 100 * img.width / img.height)
        picture = p.add_run().add_picture(str(image_path), width=Mm(width))
        picture._inline.docPr.set('descr', block['alt'])
        p = _paragraph(document.add_paragraph(), after=9, spacing=1.5, font_size=9)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _font(p.add_run(block['caption']), family, 9, '63777E')
    else:
        is_heading = kind in ('label', 'heading')
        p = _paragraph(document.add_paragraph(), before=13.5 if is_heading else 6, after=6.75 if is_heading else 6,
                       spacing=1.4 if is_heading else 1.65, keep=is_heading, font_size=12.3 if is_heading else 10.6)
        if kind == 'bullet':
            p.paragraph_format.left_indent = Mm(4.8)
            p.paragraph_format.first_line_indent = Mm(-3.4)
            _font(p.add_run('• '), family, 10.6)
        if is_heading:
            _add_runs(p, block.get('runs', [{'text': block.get('text', '')}]), family, 12.3, accent, True)
        elif kind in ('card', 'blockquote', 'flow'):
            p.paragraph_format.left_indent = p.paragraph_format.right_indent = Mm(3.5)
            p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(9), Pt(12)
            body_size = 9.6 if kind == 'card' else 10 if kind == 'blockquote' else 10.6
            line_size = max(body_size, 11.3 if block.get('title') else body_size)
            p.paragraph_format.line_spacing = Pt(line_size * (1.5 if kind == 'card' else 1.65))
            if block.get('title'):
                title = p.add_run(block['title'])
                _font(title, family, 11.3, accent)
                title.bold = True
                title.add_break()
            _add_runs(p, block['runs'], family, 9.6 if kind == 'card' else 10 if kind == 'blockquote' else 10.6)
            fill = 'EEF5F4' if kind == 'blockquote' else 'F5F9FA' if kind == 'flow' else 'FFFFFF'
            _element(p._p.get_or_add_pPr(), 'shd', val='clear', fill=fill)
            for side in ('top', 'bottom', 'right', 'left'):
                _border(p, side, accent if side == 'left' and kind != 'flow' else 'D7E2E5', 24 if side == 'left' and kind != 'flow' else 6, 7)
            # A borderless paragraph prevents Word from merging adjacent card borders.
            spacer = _paragraph(document.add_paragraph(), before=0, after=0, spacing=1, font_size=1)
            _font(spacer.add_run(''), family, 1)
        else:
            _add_runs(p, block['runs'], family, 10.6)


def _unit_text(block, entry, data, meta):
    kind = block['type']
    if kind == 'cover':
        return meta + data['title']
    if kind == 'label':
        return block['text']
    if kind == 'legend':
        return '[기출] 기출 대응 내용 · [교수 시험 언급] 명시적 시험 언급'
    if kind == 'image':
        return block['caption']
    if kind == 'table':
        return ''.join(_runs_text(cell) for index in entry['rows'] for cell in block['rows'][index])
    return ('• ' if kind == 'bullet' else '') + block.get('title', '') + _runs_text(block['runs'])


def build_native(data, base, layout, path, family):
    """Build editable objects with the page groups already confirmed in the HTML PDF."""
    units = validate_layout(data, layout)
    document = Document()
    document.core_properties.title = data['title']
    document.core_properties.author = ''
    for style in document.styles:
        if style.type == 1 or style.type == 2:
            style.font.name = family
            style.font.size = Pt(10.6)
            style.font.color.rgb = RGBColor.from_string(INK)
    for fonts in document.styles.element.iter(qn('w:rFonts')):
        for attr in list(fonts.attrib):
            if 'theme' in attr.lower():
                del fonts.attrib[attr]
        for attr in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
            fonts.set(qn('w:' + attr), family)
    normal = document.styles['Normal'].paragraph_format
    normal.space_after = Pt(6)
    normal.line_spacing = Pt(10.6 * 1.65)
    normal.widow_control = True
    meta = _header_footer(document, data, family)
    content_data = dict(data, _image_base=Path(base))
    expected = []
    for index, page in enumerate(layout['pages']):
        if index:
            section = document.add_section(WD_SECTION_START.NEW_PAGE)
            section.header.is_linked_to_previous = True
            section_break = document.paragraphs[-1]
            _paragraph(section_break, before=0, after=0, spacing=1)
            section_break.paragraph_format.line_spacing = Pt(1)
            _font(section_break.add_run(''), family, 1)
        else:
            section = document.sections[0]
        _footer(document, section, page['title'], family)
        accent = COLORS[max(page['chapter'] - 1, 0) % len(COLORS)]
        cover = next((entry for entry in page['blocks'] if entry['id'] == 'cover'), None)
        if cover is not None:
            _block(document, units['cover'], cover, content_data, meta, family, accent)
            expected.append(_unit_text(units['cover'], cover, data, meta))
        _heading(document, page, family, False, accent)
        expected.append(f'{page["chapter"]:02}' + page['title'])
        for entry in page['blocks']:
            if entry['id'] == 'cover':
                continue
            block = units[entry['id']]
            _block(document, block, entry, content_data, meta, family, accent)
            expected.append(_unit_text(block, entry, data, meta))
    document.save(path)
    with ZipFile(path) as archive:
        root = etree.fromstring(archive.read('word/document.xml'))
        actual = ''.join(root.xpath('//w:t/text()', namespaces=NS))
        if actual != ''.join(expected):
            raise RuntimeError('Native DOCX does not retain the exact reviewed text, labels, and captions')
        if root.xpath('//w:vanish | //w:webHidden', namespaces=NS):
            raise RuntimeError('Native DOCX contains hidden text')
        settings = etree.fromstring(archive.read('word/settings.xml'))
        if settings.xpath('//w:documentProtection', namespaces=NS):
            raise RuntimeError('Native DOCX is protected against editing')
    return {'exact_body_text': True, 'reviewed_characters': len(actual), 'native_tables': len(document.tables),
            'native_images': len(root.xpath('//w:drawing', namespaces=NS)), 'hidden_text': False,
            'document_protection': False, 'html_page_groups': len(layout['pages']), 'font_family': family}


def _candidate_semantics(data, layout):
    """Describe every visible source group, evidence character, and image position."""
    units = validate_layout(data, layout)
    text, shading, groups, images = [], [], [], []
    offset = 0

    def append(value, color=None):
        nonlocal offset
        text.append(value)
        shading.extend([color] * len(value))
        offset += len(value)

    def runs(items):
        for item in items:
            kinds = {entry['kind'] for entry in item.get('evidence', [])}
            append(item['text'], YELLOW if 'question' in kinds else GREEN if kinds else None)
            for kind, label, color in LABELS:
                if kind in kinds:
                    append(label, color)

    def block_text(block, entry):
        kind = block['type']
        if kind == 'cover':
            append(' · '.join(str(data[key]) for key in ('professor', 'date') if data.get(key)))
            append(data['title'])
        elif kind == 'label':
            append(block['text'])
        elif kind == 'legend':
            append('[기출] 기출 대응 내용', YELLOW)
            append(' · ')
            append('[교수 시험 언급] 명시적 시험 언급', GREEN)
        elif kind == 'table':
            for index in entry['rows']:
                for cell in block['rows'][index]:
                    runs(cell)
        elif kind == 'image':
            images.append({'path': block['path'], 'offset': offset})
            append(block['caption'])
        else:
            if kind == 'bullet':
                append('• ')
            append(block.get('title', ''))
            runs(block['runs'])

    for page in layout['pages']:
        cover = next((entry for entry in page['blocks'] if entry['id'] == 'cover'), None)
        if cover is not None:
            start = len(text)
            block_text(units['cover'], cover)
            groups.append(''.join(text[start:]))
        heading = f'{page["chapter"]:02}' + page['title']
        append(heading)
        groups.append(heading)
        for entry in page['blocks']:
            if entry['id'] != 'cover':
                start = len(text)
                block_text(units[entry['id']], entry)
                groups.append(''.join(text[start:]))
    return ''.join(text), shading, groups, images


def _candidate_content(document):
    """Keep text colors and drawing positions tied to their original character offsets."""
    text, shading, images = [], [], []
    offset = 0
    for node in document.element.body.iter():
        if node.tag == qn('w:drawing'):
            images.append({'node': node, 'offset': offset})
        elif node.tag == qn('w:t'):
            value = node.text or ''
            run = node.getparent()
            while run is not None and run.tag != qn('w:r'):
                run = run.getparent()
            fill = run.find('w:rPr/w:shd', namespaces=NS) if run is not None else None
            color = fill.get(qn('w:fill'), '').upper() if fill is not None else None
            text.append(value)
            shading.extend([color] * len(value))
            offset += len(value)
    return ''.join(text), shading, images


def _candidate_normalized(text, shading):
    normalized, colors, boundaries = [], [], [0]
    for char, color in zip(text, shading):
        char = ' ' if char.isspace() else char
        if char != ' ' or not normalized or normalized[-1] != ' ':
            normalized.append(char)
            colors.append(color)
        boundaries.append(len(normalized))
    return ''.join(normalized), colors, boundaries


def _candidate_image_matches(source, blob):
    """Accept the original image bytes or a lossless re-encoding of the same pixels."""
    from io import BytesIO

    original = Path(source).read_bytes()
    if original == blob:
        return True
    with Image.open(BytesIO(original)) as expected, Image.open(BytesIO(blob)) as actual:
        expected, actual = expected.convert('RGBA'), actual.convert('RGBA')
        return expected.size == actual.size and expected.tobytes() == actual.tobytes()


def _candidate_checks(path, data, layout, base=None):
    document = Document(path)
    expected_text, expected_shading, required, expected_images = _candidate_semantics(data, layout)
    text, shading, images = _candidate_content(document)
    expected, expected_colors, expected_offsets = _candidate_normalized(expected_text, expected_shading)
    normalized, colors, offsets = _candidate_normalized(text, shading)
    missing, cursor = [], 0
    for value in required:
        value = re.sub(r'\s+', ' ', value)
        position = normalized.find(value, cursor)
        if position < 0:
            missing.append(value)
        else:
            cursor = position + len(value)
    fonts = {value for node in document.element.xpath('//w:rFonts') for value in node.attrib.values()}
    issues = []
    if normalized != expected:
        issues.append('Reviewed text groups, titles, labels, or captions differ in content, count, or order')
    highlight_mismatches = 0
    if normalized == expected:
        highlight_mismatches = sum(
            1 for char, actual, source in zip(normalized, colors, expected_colors)
            if not char.isspace() and (source in (YELLOW, GREEN) or actual in (YELLOW, GREEN))
            and actual != source)
        if highlight_mismatches:
            issues.append('Evidence text or labels lost their exact yellow/green run shading positions')
    image_mismatches = 0
    if len(images) != len(expected_images) or document.element.xpath('//w:pict'):
        issues.append('Source image drawing count was not preserved')
    image_base = Path(base if base is not None else data.get('_image_base', Path(path).parent))
    for actual, source in zip(images, expected_images):
        blips = list(actual['node'].iter(qn('a:blip')))
        try:
            if len(blips) != 1:
                raise ValueError('A source image must be one embedded drawing')
            related = document.part.related_parts[blips[0].get(qn('r:embed'))]
            if not _candidate_image_matches(image_base / source['path'], related.blob):
                raise ValueError('Embedded image bytes and pixels differ from the source')
        except (KeyError, OSError, ValueError):
            image_mismatches += 1
        if normalized == expected and offsets[actual['offset']] != expected_offsets[source['offset']]:
            issues.append('A source image moved away from its reviewed text and caption position')
    if image_mismatches:
        issues.append(f'{image_mismatches} embedded images do not retain the source bytes or pixels')
    if not fonts or any(name.startswith('Type3 ') for name in fonts):
        issues.append('PDF Type3 font names cannot preserve the source family in Word')
    if not any(name in {'RIDIBatang-9', '리디바탕-9', 'StudyRidi9'} for name in fonts):
        issues.append('Source study font family is absent')
    bold_required = any(run.get('bold') for block in _units(data).values() for run in block.get('runs', []))
    bold = document.element.xpath('//w:b[not(@w:val="0") and not(@w:val="false")]')
    if bold_required and not bold:
        issues.append('Source bold emphasis is absent')
    sizes = {float(node.get(qn('w:val'))) / 2 for node in document.element.xpath('//w:sz')}
    if any(not any(abs(size - expected) <= .15 for size in sizes) for expected in (20, 28)):
        issues.append('Numbered page heading sizes were not preserved')
    expected_tables = sum(1 for page in layout['pages'] for entry in page['blocks']
                          if _units(data)[entry['id']]['type'] == 'table')
    if len(document.element.xpath('//w:tbl')) != expected_tables:
        issues.append('PDF recovery fragmented or changed native table structure')
    if expected_tables:
        header_fills = [node for node in document.element.xpath('//w:tcPr/w:shd')
                        if node.get(qn('w:fill'), '').upper() in COLORS]
        expected_header_cells = sum(len(_units(data)[entry['id']]['rows'][0])
                                    for page in layout['pages'] for entry in page['blocks']
                                    if _units(data)[entry['id']]['type'] == 'table')
        if len(header_fills) < expected_header_cells:
            issues.append('Full teal table-header shading was not preserved')
    breaks = len(document.element.xpath('//w:pageBreakBefore[not(@w:val="0")]'))
    breaks += len(document.element.xpath('//w:br[@w:type="page"]'))
    breaks += max(0, len(document.sections) - 1)
    if breaks != len(layout['pages']) - 1:
        issues.append('Confirmed HTML page groups were not preserved')
    return {'passed': not issues, 'issues': issues, 'missing_span_count': len(missing),
            'text_characters': len(text), 'native_tables': len(document.element.xpath('//w:tbl')),
            'ordered_source_text': normalized == expected, 'highlight_mismatch_characters': highlight_mismatches,
            'native_images': len(images), 'image_mismatch_count': image_mismatches,
            'font_families': sorted(fonts)}


def convert_study_docx(pdf, docx, work, data, base, layout):
    """Try PDF recovery, then recover from reviewed data when source-design gates fail."""
    pdf, docx, work, base = map(Path, (pdf, docx, work, base))
    if not pdf.is_file() or pdf.resolve() == docx.resolve() or docx.exists():
        raise ValueError('DOCX conversion requires an existing PDF and a fresh distinct DOCX path')
    units = validate_layout(data, layout)
    before = _sha(pdf)
    run_dir = work / ('editable-' + uuid.uuid4().hex)
    run_dir.mkdir(parents=True)
    candidate = run_dir / 'pdf2docx.docx'
    attempt = {'attempted': True, 'candidate': str(candidate)}
    try:
        from pdf2docx import Converter
        converter = Converter(str(pdf))
        try:
            converter.convert(str(candidate), multi_processing=False)
        finally:
            converter.close()
        attempt['checks'] = _candidate_checks(candidate, data, layout, base)
    except Exception as error:
        attempt['error'] = f'{type(error).__name__}: {error}'
    from font_support import ensure_word_font, embed_document_font
    font = ensure_word_font(run_dir)
    family = font['family']
    native = run_dir / 'native.docx'
    if attempt.get('checks', {}).get('passed'):
        document = Document(candidate)
        for node in document.element.xpath('//w:rFonts'):
            for attr in list(node.attrib):
                if 'theme' in attr.lower():
                    del node.attrib[attr]
            for attr in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
                node.set(qn('w:' + attr), family)
        document.save(native)
        checks = dict(attempt['checks'])
        method = 'pdf2docx'
    else:
        checks = build_native(data, base, layout, native, family)
        method = 'reviewed-json-native-recovery'
    embedded = embed_document_font(native, font['font_path'])
    if _sha(pdf) != before:
        raise RuntimeError('The canonical HTML PDF changed during DOCX recovery')
    checks['canonical_pdf_unchanged'] = True
    checks['font_embedded'] = True
    metadata = {'method': method, 'pdf_to_docx_attempt': attempt,
                'checks': checks, 'font': font, 'font_embedding': embedded,
                'rendered_layout_status': 'pending', 'native_page_groups': len(layout['pages']),
                'retained_units': len(units), 'work_directory': str(run_dir)}
    (run_dir / 'conversion.json').write_text(json.dumps(metadata, ensure_ascii=False, indent=2), encoding='utf-8')
    docx.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(native, docx)
    return metadata
