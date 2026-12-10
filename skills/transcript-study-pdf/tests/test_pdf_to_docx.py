"""Gate source retention and editable recovery without requiring a visible Word app."""
import importlib.util
from pathlib import Path
import sys
from types import SimpleNamespace

from docx import Document
from docx.oxml.ns import qn
from PIL import Image
import pytest

SCRIPT = Path(__file__).resolve().parents[1] / 'scripts/pdf_to_docx.py'
spec = importlib.util.spec_from_file_location('study_pdf_to_docx', SCRIPT)
module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(module)


def fixture_data():
    run = lambda text, **kwargs: {'text': text, **kwargs}
    data = {'title': '임상화학 시험', 'professor': '담당 교수', 'date': '11.16',
            'keywords': [{'runs': [run('키워드 α')]}],
            'key_summary': [{'runs': [run('요약 내용', bold=True)]}],
            'sections': [{'title': '검사의 원리', 'blocks': [
                {'type': 'heading', 'runs': [run('정확한 의미')]},
                {'type': 'paragraph', 'runs': [run('공백과 punctuation: ', bold=True),
                    run('기출 및 시험.', evidence=[{'kind': 'question'}, {'kind': 'professor_exam'}])]},
                {'type': 'table', 'rows': [[[run('항목')], [run('설명')]],
                                           [[run('첫째')], [run('표 안의 정확한 공백')]],
                                           [[run('둘째')], [run('반복하지 않는 행')]]]},
                {'type': 'card', 'title': '카드 제목', 'runs': [run('카드 내용')]},
                {'type': 'image', 'path': 'sample.png', 'caption': '그림 설명 보존', 'alt': '실제 그림'},
            ]}]}
    summary = ['cover', 'keywords-title', 'keyword-0', 'summary-title', 'summary-0', 'legend']
    layout = {'pages': [
        {'page': 1, 'chapter': 0, 'section_index': None, 'title': '핵심 요약',
         'blocks': [{'id': name} for name in summary]},
        {'page': 2, 'chapter': 1, 'section_index': 0, 'title': '검사의 원리',
         'blocks': [{'id': 's1-b0'}, {'id': 's1-b1'}, {'id': 's1-b2', 'rows': [0, 1]}]},
        {'page': 3, 'chapter': 1, 'section_index': 0, 'title': '검사의 원리',
         'blocks': [{'id': 's1-b2', 'rows': [0, 2]}, {'id': 's1-b3'}, {'id': 's1-b4'}]},
    ]}
    return data, layout


def test_recovery_retains_runs_rows_captions_and_editable_objects(tmp_path):
    data, layout = fixture_data()
    Image.new('RGB', (120, 60), 'white').save(tmp_path / 'sample.png')
    path = tmp_path / 'recovered.docx'
    checks = module.build_native(data, tmp_path, layout, path, 'StudyRidi9')
    assert checks['exact_body_text'] is True
    assert checks['native_tables'] == 2
    assert checks['native_images'] == 1
    document = Document(path)
    assert document.tables[0].cell(1, 1).text == '표 안의 정확한 공백'
    assert document.tables[1].cell(1, 1).text == '반복하지 않는 행'
    assert document.tables[0].cell(0, 0).text == document.tables[1].cell(0, 0).text == '항목'
    content = ''.join(document.element.xpath('//w:t/text()'))
    assert '공백과 punctuation: 기출 및 시험. [기출] [교수 시험 언급]' in content
    assert '카드 제목카드 내용그림 설명 보존' in content
    assert len(document.sections) == 3
    assert document.sections[0].footer.paragraphs[0].text.startswith('핵심 요약')
    assert document.sections[1].footer.paragraphs[0].text.startswith('검사의 원리')
    assert document.sections[2].footer.paragraphs[0].text.startswith('검사의 원리')
    assert len(document.element.xpath('//w:shd[@w:fill="285E70"]')) == 4
    assert not document.element.xpath('//w:vanish | //w:webHidden')
    assert all(node.get(qn('w:eastAsia')) == 'StudyRidi9' for node in document.element.xpath('//w:rFonts'))
    # Text remains a native editable cell and can be changed without replacing an image.
    document.tables[0].cell(1, 1).text = '편집한 내용'
    edited = tmp_path / 'edited.docx'
    document.save(edited)
    assert Document(edited).tables[0].cell(1, 1).text == '편집한 내용'


@pytest.mark.parametrize('defect', ['missing_block', 'missing_row', 'duplicate_row', 'duplicate_block', 'row_order', 'block_order'])
def test_incomplete_or_duplicate_page_membership_fails_before_output(tmp_path, defect):
    data, layout = fixture_data()
    if defect == 'missing_block':
        layout['pages'][0]['blocks'].pop()
    elif defect == 'missing_row':
        layout['pages'][2]['blocks'][0]['rows'] = [0]
    elif defect == 'duplicate_row':
        layout['pages'][2]['blocks'][0]['rows'] = [0, 1, 2]
    elif defect == 'duplicate_block':
        layout['pages'][0]['blocks'].append({'id': 'keyword-0'})
    elif defect == 'row_order':
        layout['pages'][1]['blocks'][2]['rows'] = [0, 2]
        layout['pages'][2]['blocks'][0]['rows'] = [0, 1]
    else:
        layout['pages'][1]['blocks'][:2] = reversed(layout['pages'][1]['blocks'][:2])
    out = tmp_path / 'invalid.docx'
    with pytest.raises(ValueError):
        module.build_native(data, tmp_path, layout, out, 'StudyRidi9')
    assert not out.exists()


def test_failed_pdf_conversion_records_reason_preserves_pdf_and_recovers(tmp_path, monkeypatch):
    data, layout = fixture_data()
    Image.new('RGB', (20, 10), 'white').save(tmp_path / 'sample.png')
    source = tmp_path / 'source.pdf'
    source.write_bytes(b'canonical HTML PDF bytes')
    class BrokenConverter:
        def __init__(self, path):
            raise RuntimeError('Type3 conversion failed')
    monkeypatch.setitem(sys.modules, 'pdf2docx', SimpleNamespace(Converter=BrokenConverter))
    monkeypatch.setitem(sys.modules, 'font_support', SimpleNamespace(
        ensure_word_font=lambda work: {'family': 'StudyRidi9', 'font_path': 'test-font.ttf'},
        embed_document_font=lambda path, font: {'embedded': True}))
    target = tmp_path / 'result.docx'
    result = module.convert_study_docx(source, target, tmp_path / 'work', data, tmp_path, layout)
    assert result['method'] == 'reviewed-json-native-recovery'
    assert 'Type3 conversion failed' in result['pdf_to_docx_attempt']['error']
    assert result['checks']['canonical_pdf_unchanged'] is True
    assert source.read_bytes() == b'canonical HTML PDF bytes'
    assert target.exists()
    assert Path(result['work_directory'], 'conversion.json').exists()


def test_existing_delivery_is_never_reused_or_overwritten(tmp_path):
    source, target = tmp_path / 'source.pdf', tmp_path / 'result.docx'
    source.write_bytes(b'original pdf')
    target.write_bytes(b'old docx')
    data, layout = fixture_data()
    with pytest.raises(ValueError, match='fresh distinct'):
        module.convert_study_docx(source, target, tmp_path / 'work', data, tmp_path, layout)
    assert target.read_bytes() == b'old docx'
    assert source.read_bytes() == b'original pdf'


def test_native_failure_does_not_publish_a_partial_delivery(tmp_path, monkeypatch):
    data, layout = fixture_data()
    source = tmp_path / 'source.pdf'
    source.write_bytes(b'canonical')
    monkeypatch.setitem(sys.modules, 'pdf2docx', None)
    monkeypatch.setitem(sys.modules, 'font_support', SimpleNamespace(
        ensure_word_font=lambda work: {'family': 'StudyRidi9', 'font_path': 'test-font.ttf'},
        embed_document_font=lambda *args: {}))
    # The referenced image is deliberately absent.
    target = tmp_path / 'result.docx'
    with pytest.raises(FileNotFoundError):
        module.convert_study_docx(source, target, tmp_path / 'work', data, tmp_path, layout)
    assert not target.exists()


def native_candidate(tmp_path, data=None, layout=None):
    if data is None:
        data, layout = fixture_data()
    Image.new('RGB', (120, 60), 'white').save(tmp_path / 'sample.png')
    path = tmp_path / 'candidate.docx'
    module.build_native(data, tmp_path, layout, path, 'StudyRidi9')
    return path, data, layout


def test_clean_native_candidate_passes_source_gate(tmp_path):
    path, data, layout = native_candidate(tmp_path)
    checks = module._candidate_checks(path, data, layout, tmp_path)
    assert checks['passed'], checks['issues']
    assert checks['ordered_source_text'] is True
    assert checks['native_images'] == 1
    assert checks['highlight_mismatch_characters'] == 0


def test_native_line_heights_match_html_without_shrinking_fonts_or_clipping_images(tmp_path):
    path, _, _ = native_candidate(tmp_path)
    document = Document(path)
    body = next(p for p in document.paragraphs if p.text.startswith('공백과 punctuation: '))
    heading = next(p for p in document.paragraphs if p.text == '01\t검사의 원리')
    table = document.tables[0].cell(1, 0).paragraphs[0]
    for paragraph, size, multiplier in [(body, 10.6, 1.65), (table, 9.3, 1.6), (heading, 28, 1.15)]:
        spacing = paragraph._p.find('w:pPr/w:spacing', namespaces=module.NS)
        assert spacing.get(qn('w:lineRule')) == 'exact'
        assert int(spacing.get(qn('w:line'))) / 20 == pytest.approx(size * multiplier, abs=.05)
        # OOXML run sizes use half-points; retain the configured size's existing encoding.
        encoded_size = paragraph.runs[0]._element.find('w:rPr/w:sz', namespaces=module.NS)
        assert int(encoded_size.get(qn('w:val'))) == int(size * 2)
    drawing = document.element.xpath('//w:drawing')[0]
    picture_spacing = drawing.getparent().getparent().find('w:pPr/w:spacing', namespaces=module.NS)
    assert picture_spacing.get(qn('w:lineRule')) == 'auto'
    assert int(picture_spacing.get(qn('w:line'))) == 240


@pytest.mark.parametrize('remove', ['drawings', 'shading', 'both'])
def test_candidate_rejects_removed_source_images_and_highlights(tmp_path, remove):
    path, data, layout = native_candidate(tmp_path)
    document = Document(path)
    selectors = {'drawings': '//w:drawing', 'shading': '//w:rPr/w:shd',
                 'both': '//w:drawing | //w:rPr/w:shd'}
    for node in document.element.xpath(selectors[remove]):
        node.getparent().remove(node)
    document.save(path)
    checks = module._candidate_checks(path, data, layout, tmp_path)
    assert checks['passed'] is False
    if remove in ('drawings', 'both'):
        assert any('image drawing count' in issue for issue in checks['issues'])
    if remove in ('shading', 'both'):
        assert checks['highlight_mismatch_characters'] > 0


@pytest.mark.parametrize('replacement', ['different_pixels', 'lossless_reencoding'])
def test_candidate_checks_embedded_image_identity(tmp_path, replacement):
    from io import BytesIO

    path, data, layout = native_candidate(tmp_path)
    document = Document(path)
    blip = next(document.element.iter(qn('a:blip')))
    part = document.part.related_parts[blip.get(qn('r:embed'))]
    buffer = BytesIO()
    if replacement == 'different_pixels':
        Image.new('RGB', (120, 60), 'black').save(buffer, format='PNG')
    else:
        Image.new('RGBA', (120, 60), 'white').save(buffer, format='PNG', compress_level=0)
    part._blob = buffer.getvalue()
    document.save(path)
    checks = module._candidate_checks(path, data, layout, tmp_path)
    assert checks['native_images'] == 1
    assert checks['passed'] is (replacement == 'lossless_reencoding'), checks['issues']
    assert checks['image_mismatch_count'] == (replacement == 'different_pixels')


@pytest.mark.parametrize('target', ['text', 'question_label', 'professor_label'])
def test_candidate_rejects_highlight_moved_to_duplicate_phrase(tmp_path, target):
    from copy import deepcopy

    data, layout = fixture_data()
    evidence_runs = data['sections'][0]['blocks'][1]['runs']
    phrase = {'text': evidence_runs[1]['text'], 'question_label': ' [기출]',
              'professor_label': ' [교수 시험 언급]'}[target]
    evidence_runs.append({'text': phrase})
    path, data, layout = native_candidate(tmp_path, data, layout)
    assert module._candidate_checks(path, data, layout, tmp_path)['passed']
    document = Document(path)
    paragraphs = [p for p in document.paragraphs if p.text.startswith('공백과 punctuation: ')]
    same_text_runs = [run for run in paragraphs[0].runs if run.text == phrase]
    assert len(same_text_runs) == 2
    original = same_text_runs[0]._element.find('w:rPr/w:shd', namespaces=module.NS)
    same_text_runs[1]._element.get_or_add_rPr().append(deepcopy(original))
    original.getparent().remove(original)
    document.save(path)
    checks = module._candidate_checks(path, data, layout, tmp_path)
    assert checks['ordered_source_text'] is True
    assert checks['passed'] is False
    assert checks['highlight_mismatch_characters'] > 0


@pytest.mark.parametrize('kind', ['question', 'professor_exam'])
def test_candidate_rejects_wrong_evidence_run_color(tmp_path, kind):
    data, layout = fixture_data()
    data['sections'][0]['blocks'][1]['runs'].append({'text': '색상 검사', 'evidence': [{'kind': kind}]})
    path, data, layout = native_candidate(tmp_path, data, layout)
    assert module._candidate_checks(path, data, layout, tmp_path)['passed']
    document = Document(path)
    run = next(run for paragraph in document.paragraphs for run in paragraph.runs if run.text == '색상 검사')
    shading = run._element.find('w:rPr/w:shd', namespaces=module.NS)
    shading.set(qn('w:fill'), module.GREEN if kind == 'question' else module.YELLOW)
    document.save(path)
    checks = module._candidate_checks(path, data, layout, tmp_path)
    assert checks['passed'] is False
    assert checks['highlight_mismatch_characters'] > 0


@pytest.mark.parametrize('defect', ['card_title', 'flow_title', 'duplicate_span', 'missing_repeated_span', 'order'])
def test_candidate_rejects_changed_semantic_groups(tmp_path, defect):
    data, layout = fixture_data()
    if defect == 'flow_title':
        data['sections'][0]['blocks'][3]['type'] = 'flow'
    if defect == 'missing_repeated_span':
        data['sections'][0]['blocks'][3]['runs'] = [{'text': '요약 내용', 'bold': True}]
    path, data, layout = native_candidate(tmp_path, data, layout)
    document = Document(path)
    card = next(p for p in document.paragraphs if p.text.startswith('카드 제목'))
    if defect in ('card_title', 'flow_title'):
        card.runs[0]._element.getparent().remove(card.runs[0]._element)
    elif defect == 'duplicate_span':
        card.add_run('카드 내용')
    elif defect == 'missing_repeated_span':
        card.runs[-1]._element.getparent().remove(card.runs[-1]._element)
    else:
        heading = next(p for p in document.paragraphs if p.text == '정확한 의미')
        content = next(p for p in document.paragraphs if p.text.startswith('공백과 punctuation: '))
        content._p.addnext(heading._p)
    document.save(path)
    checks = module._candidate_checks(path, data, layout, tmp_path)
    assert checks['passed'] is False
    assert checks['ordered_source_text'] is False


def test_candidate_rejects_image_moved_after_caption(tmp_path):
    path, data, layout = native_candidate(tmp_path)
    document = Document(path)
    drawing = document.element.xpath('//w:drawing')[0]
    image_paragraph = drawing.getparent().getparent()
    caption = next(p for p in document.paragraphs if p.text == '그림 설명 보존')
    caption._p.addnext(image_paragraph)
    document.save(path)
    checks = module._candidate_checks(path, data, layout, tmp_path)
    assert checks['ordered_source_text'] is True
    assert checks['image_mismatch_count'] == 0
    assert checks['passed'] is False
    assert any('caption position' in issue for issue in checks['issues'])
