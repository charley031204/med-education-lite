"""Synthetic study fixtures with artifacts under outputs/transcript-study-pdf-tests."""
import copy
import io
import json
import os
import subprocess
import sys
import unittest
import uuid
from contextlib import redirect_stdout
from importlib.util import module_from_spec, spec_from_file_location
from pathlib import Path
from unittest.mock import patch

SKILL = Path(__file__).resolve().parents[1]
OUTPUTS = SKILL.parents[1] / 'outputs/transcript-study-pdf-tests'


def load_script(name):
    spec = spec_from_file_location(f'transcript_study_pdf_{name}', SKILL / 'scripts' / f'{name}.py')
    module = module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


prepare_study = load_script('prepare_study')
render_study = load_script('render_study')


class StudyTests(unittest.TestCase):
    def setUp(self):
        if 'prepare_study' in sys.modules:
            self.addCleanup(sys.modules.__setitem__, 'prepare_study', sys.modules['prepare_study'])
        else:
            self.addCleanup(sys.modules.pop, 'prepare_study', None)
        sys.modules['prepare_study'] = prepare_study
        self.work = OUTPUTS / uuid.uuid4().hex
        self.work.mkdir(parents=True)
        (self.work / 'transcript.md').write_text('# Example\n## PART 1 — 교정 스크립트\n교수: 검체 A와 B의 차이는 시험에 출제합니다.\n## PART 2 — 강의 정리본\n검체 A는 조건 1에서 관찰한다.\n\n---\n\n### 비교\n검체 B는 조건 2에서 관찰할 수 있다.\n', encoding='utf-8')
        (self.work / 'lecture.md').write_text('조건 1과 조건 2를 비교한다.\n그림 1. 검체 비교 도식\n', encoding='utf-8')
        (self.work / 'questions.md').write_text('2024 Q1. 검체 A와 B의 차이는?\n', encoding='utf-8')
        self.yellow = {'kind': 'question', 'source': 'questions.md', 'quote': '검체 A와 B의 차이는?', 'locator': '2024 Q1', 'match_reason': '문항이 검체 A와 B의 조건 차이를 묻는다.'}
        self.green = {'kind': 'professor_exam', 'source': 'transcript.md', 'quote': '교수: 검체 A와 B의 차이는 시험에 출제합니다.', 'locator': 'PART 1 첫 발언', 'explicit': True, 'match_reason': '교수가 같은 비교를 시험 범위로 직접 지목했다.'}
        ground = {'source': 'transcript.md', 'quote': '검체 A는 조건 1에서 관찰한다.', 'locator': 'PART 2'}
        self.data = {'title': '검체 비교 학습 정리', 'transcript': 'transcript.md', 'lecture': 'lecture.md', 'question_sources': ['questions.md'], 'include_images': False,
                     'keywords': [{'runs': [{'text': '검체 A'}], 'grounding': [ground]}],
                     'key_summary': [{'runs': [{'text': '검체 A는 조건 1에서 관찰한다.'}], 'grounding': [ground]}],
                     'sections': [{'title': '검체 관찰 조건', 'blocks': [
                         {'type': 'paragraph', 'runs': [{'text': '검체 A는 조건 1에서 관찰한다.', 'evidence': [self.yellow, self.green]}]},
                         {'type': 'paragraph', 'runs': [{'text': '검체 B는 조건 2에서 관찰할 수 있다.'}]},
                         {'type': 'table', 'rows': [[[{'text': '검체'}], [{'text': '관찰 조건'}]], [[{'text': '검체 A'}], [{'text': '조건 1'}]], [[{'text': '검체 B'}], [{'text': '조건 2'}]]]}]}]}

    def test_pt2_keeps_internal_rules(self):
        extracted = prepare_study.extract_pt2((self.work / 'transcript.md').read_text(encoding='utf-8'))
        self.assertIn('---', extracted)
        self.assertIn('### 비교', extracted)
        self.assertNotIn('교수:', extracted)
        with self.assertRaises(ValueError):
            prepare_study.extract_pt2('## PART 2\nA\n## PART 2\nB')
        with self.assertRaises(ValueError):
            prepare_study.extract_pt2('## PART 2\nA\n## PART 3\nB')

    def test_evidence_and_grounding_fail_closed(self):
        render_study.validate(self.data, self.work)
        for key, value in [('quote', '없는 근거'), ('explicit', False), ('source', 'lecture.md')]:
            broken = copy.deepcopy(self.data)
            broken['sections'][0]['blocks'][0]['runs'][0]['evidence'][1][key] = value
            with self.assertRaises(ValueError):
                render_study.validate(broken, self.work)
        broken = copy.deepcopy(self.data)
        broken['question_sources'] = []
        with self.assertRaises(ValueError):
            render_study.validate(broken, self.work)

    def test_html_restores_design_and_escapes_content(self):
        self.data['title'] = '검체 <비교>'
        html = render_study.build_html(self.data, self.work)
        self.assertIn('검체 &lt;비교&gt;', html)
        self.assertIn('class="pagehead"', html)
        self.assertIn('class="cover"', html)
        self.assertIn('class="running"', html)
        self.assertIn('class="footer"', html)
        self.assertIn('data:font/otf;base64,', html)
        self.assertIn('background:var(--accent)', html)
        self.assertIn('[기출]', html)
        self.assertIn('[교수 시험 언급]', html)
        self.assertIn('<thead>', html)
        self.assertNotIn('Malgun Gothic</', html)

    def test_explicit_block_page_break_is_preserved(self):
        self.data['sections'][0]['blocks'][1]['page_break_before'] = True
        html = render_study.build_html(self.data, self.work)
        self.assertIn('data-unit="s1-b1" data-page-break="before"', html)

    def test_original_css_bytes_are_preserved(self):
        canonical = subprocess.check_output(['git', 'show', 'v1.3.5:skills/transcript-study-pdf/assets/study.css'], cwd=SKILL.parents[1])
        self.assertEqual((SKILL / 'assets/study.css').read_bytes(), canonical)

    def test_reference_grounding_and_correction_are_verified(self):
        (self.work / 'reference.md').write_text('조건 1은 A의 관찰 조건이다.', encoding='utf-8')
        self.data['reference_sources'] = [{'path': 'reference.md', 'title': '검체학 교과서', 'url': 'https://example.org/book', 'locator': 'chapter 1'}]
        ground = {'source': 'reference.md', 'quote': '조건 1은 A의 관찰 조건이다.', 'locator': 'chapter 1'}
        self.data['keywords'][0]['grounding'] = [ground]
        self.data['corrections'] = [{'source': 'transcript.md', 'locator': 'PART 2', 'before': '검체 A는 조건 1에서 관찰한다.', 'after': '조건 1은 A의 관찰 조건이다.', 'reason': '표준 용어로 교정', 'grounding': [ground]}]
        render_study.validate(self.data, self.work)
        broken = copy.deepcopy(self.data)
        broken['corrections'][0]['before'] = '존재하지 않는 원문'
        with self.assertRaises(ValueError):
            render_study.validate(broken, self.work)
        broken = copy.deepcopy(self.data)
        broken['reference_sources'] = []
        with self.assertRaises(ValueError):
            render_study.validate(broken, self.work)
        broken = copy.deepcopy(self.data)
        broken['keywords'][0]['grounding'] = []
        with self.assertRaises(ValueError):
            render_study.validate(broken, self.work)

    def test_cli_reports_docx_and_pdf_without_repeating_source_text(self):
        import fitz

        private_text = 'PRIVATE_MEDICAL_TEXT 25 mg/kg [?]'
        self.data['sections'][0]['blocks'].append(
            {'type': 'paragraph', 'runs': [{'text': private_text}]}
        )
        source = self.work / 'study.json'
        source.write_text(json.dumps(self.data, ensure_ascii=False), encoding='utf-8')
        output = self.work / 'study'
        qa = self.work / 'qa'
        docx, pdf = output.with_suffix('.docx'), output.with_suffix('.pdf')

        def render_fixture(input_html, target_pdf, work):
            self.assertIn(private_text, input_html.read_text(encoding='utf-8'))
            with fitz.open() as fixture:
                page = fixture.new_page()
                page.insert_text((72, 72), private_text)
                fixture.save(target_pdf)
            return {'pages': [{}]}

        def docx_fixture(input_pdf, target_docx, work, data, base, layout):
            from docx import Document
            document = Document()
            document.add_paragraph(private_text)
            document.save(target_docx)
            return {'method': 'test-fixture'}

        original_inspect = render_study.inspect_pdf

        stdout = io.StringIO()
        argv = ['render_study.py', str(source), '--output', str(output), '--work-dir', str(qa)]
        with (
            patch.object(sys, 'argv', argv),
            patch.object(render_study, 'render_html_pdf', side_effect=render_fixture) as converter,
            patch.object(render_study, 'convert_docx', side_effect=docx_fixture),
            patch.object(render_study, 'inspect_pdf', side_effect=lambda pdf, work, **kwargs: original_inspect(pdf, work, 'Helvetica')),
            redirect_stdout(stdout),
        ):
            self.assertEqual(render_study.main(), 0)
        converter.assert_called_once()
        self.assertNotIn(private_text, stdout.getvalue())
        report = json.loads(stdout.getvalue())
        self.assertEqual(report, json.loads((qa / 'qc.json').read_text(encoding='utf-8')))
        self.assertEqual(report['docx_sha256'], render_study.sha(docx))
        self.assertEqual(report['pdf_sha256'], render_study.sha(pdf))
        self.assertTrue((Path(report['run_dir']) / 'page-1.png').is_file())
        self.assertEqual(report['visual_review'], 'pending')
        self.assertFalse(output.with_suffix('.html').exists())
        self.assertFalse(output.with_suffix('.goodnotes').exists())

    @unittest.skipUnless(os.environ.get('STUDY_TEST_HTML') == '1', 'Set STUDY_TEST_HTML=1 for Chromium integration')
    def test_real_html_pagination_preserves_rows_headings_and_font(self):
        table = self.data['sections'][0]['blocks'][-1]
        table['rows'].extend([[[{'text': f'검체 {index}'}], [{'text': '조건을 확인한다. ' * 8}]] for index in range(40)])
        self.data['sections'][0]['blocks'].insert(2, {'type': 'heading', 'runs': [{'text': '검체 조건 비교'}]})
        self.data['sections'].append({'title': '둘째 주제', 'blocks': [{'type': 'paragraph', 'runs': [{'text': '다음 주제의 시작이다.'}]}]})
        html = self.work / 'study.html'
        html.write_text(render_study.build_html(self.data, self.work), encoding='utf-8')
        layout = render_study.render_html_pdf(html, self.work / 'study.pdf', self.work)
        report = render_study.inspect_pdf(self.work / 'study.pdf', self.work, font_proof=layout['font_checks'])
        self.assertEqual(report['issues'], [])
        self.assertEqual(render_study.verify_pdf_text(self.work / 'study.pdf', layout), [])
        self.assertEqual(report['pages'], len(layout['pages']))
        self.assertGreater(report['pages'], 3)
        self.assertEqual(layout['pages'][0]['chapter'], 0)
        self.assertEqual(layout['pages'][-1]['chapter'], 2)
        rows = []
        for page in layout['pages']:
            self.assertLess(page['content_bottom_px'], page['footer_top_px'])
            self.assertNotEqual(page['blocks'][-1]['type'], 'h4')
            for block in page['blocks']:
                if block['type'] == 'table':
                    self.assertEqual(block['rows'][0], 0)
                    rows.extend(block['rows'][1:])
        self.assertEqual(rows, list(range(1, len(table['rows']))))
        import fitz
        with fitz.open(self.work / 'study.pdf') as pdf:
            text = ''.join(page.get_text() for page in pdf)
        self.assertIn('[기출]', text)
        self.assertIn('[교수 시험 언급]', text)
        print('Study Chromium QA:', self.work)

    @unittest.skipUnless(os.environ.get('STUDY_TEST_HTML') == '1', 'Set STUDY_TEST_HTML=1 for Chromium integration')
    def test_oversized_block_fails_without_shrinking(self):
        self.data['sections'][0]['blocks'] = [{'type': 'paragraph', 'runs': [{'text': '매우 긴 설명이다. ' * 3000}]}]
        html = self.work / 'study.html'
        html.write_text(render_study.build_html(self.data, self.work), encoding='utf-8')
        with self.assertRaisesRegex(Exception, 'exceeds one page'):
            render_study.render_html_pdf(html, self.work / 'study.pdf', self.work)
        self.assertFalse((self.work / 'study.pdf').exists())

    @unittest.skipUnless(os.environ.get('STUDY_TEST_HTML') == '1', 'Set STUDY_TEST_HTML=1 for Chromium integration')
    def test_missing_symbol_cannot_hide_supported_character_fallback(self):
        self.data['sections'][0]['blocks'][0]['runs'] = [{'text': '정상 한글과 α 기호 '}, {'text': 'ABC', 'bold': True}]
        html = self.work / 'study.html'
        html.write_text(render_study.build_html(self.data, self.work).replace('<strong>ABC</strong>', '<strong style="font-family:Arial">ABC</strong>'), encoding='utf-8')
        with self.assertRaisesRegex(RuntimeError, 'font verification failed'):
            render_study.render_html_pdf(html, self.work / 'study.pdf', self.work)

    @unittest.skipUnless(os.environ.get('STUDY_TEST_HTML') == '1', 'Set STUDY_TEST_HTML=1 for Chromium integration')
    def test_missing_subscript_uses_symbol_fallback_only(self):
        self.data['sections'][0]['blocks'][0]['runs'] = [{'text': '측정 시점 T₀에서 HbA1c 수치를 확인한다.'}]
        html = self.work / 'study.html'
        html.write_text(render_study.build_html(self.data, self.work), encoding='utf-8')
        layout = render_study.render_html_pdf(html, self.work / 'study.pdf', self.work)
        checked = [item for item in layout['font_checks'] if '₀' in item['unsupported_characters']]
        self.assertTrue(checked)
        self.assertTrue(all(item['verified'] and item['supported_character_fonts'] for item in checked))

    @unittest.skipUnless(os.environ.get('STUDY_TEST_HTML') == '1', 'Set STUDY_TEST_HTML=1 for Chromium integration')
    def test_short_table_stays_whole_and_explicit_break_starts_page(self):
        table = self.data['sections'][0]['blocks'][-1]
        self.data['sections'][0]['blocks'] = [
            {'type': 'paragraph', 'runs': [{'text': f'문단 {index}의 짧은 설명이다.'}]} for index in range(25)
        ] + [{'type': 'heading', 'runs': [{'text': '표의 소제목'}]}, table]
        self.data['sections'].append({'title': '다음 주제', 'blocks': [
            {'type': 'paragraph', 'runs': [{'text': '첫 페이지 내용'}]},
            {'type': 'paragraph', 'page_break_before': True, 'runs': [{'text': '명시적으로 나눈 페이지 내용'}]}
        ]})
        html = self.work / 'study.html'
        html.write_text(render_study.build_html(self.data, self.work), encoding='utf-8')
        layout = render_study.render_html_pdf(html, self.work / 'study.pdf', self.work)
        tables = [block for page in layout['pages'] for block in page['blocks'] if block['type'] == 'table']
        self.assertEqual(len(tables), 1)
        self.assertEqual(tables[0]['rows'], [0, 1, 2])
        second = [page for page in layout['pages'] if page['chapter'] == 2]
        self.assertEqual(len(second), 2)
        self.assertEqual(second[1]['blocks'][0]['id'], 's2-b1')
        self.assertEqual(render_study.verify_pdf_text(self.work / 'study.pdf', layout), [])

    @unittest.skipUnless(os.environ.get('STUDY_TEST_HTML') == '1', 'Set STUDY_TEST_HTML=1 for Chromium integration')
    def test_requested_image_is_embedded_with_caption(self):
        from PIL import Image
        import fitz
        Image.new('RGB', (600, 200), '#285e70').save(self.work / 'figure.png')
        self.data['include_images'] = True
        self.data['sections'][0]['blocks'].append({'type': 'image', 'path': 'figure.png', 'caption': '그림 1. 검체 비교 도식', 'alt': '검체 비교', 'source': {'source': 'lecture.md', 'quote': '그림 1. 검체 비교 도식', 'locator': '그림 1'}})
        render_study.validate(self.data, self.work)
        html = self.work / 'study.html'
        html.write_text(render_study.build_html(self.data, self.work), encoding='utf-8')
        layout = render_study.render_html_pdf(html, self.work / 'study.pdf', self.work)
        with fitz.open(self.work / 'study.pdf') as pdf:
            self.assertEqual(sum(len(page.get_images()) for page in pdf), 1)
        self.assertEqual(render_study.verify_pdf_text(self.work / 'study.pdf', layout), [])

    def test_image_permission_and_missing_caption(self):
        from PIL import Image
        Image.new('RGB', (600, 200), 'white').save(self.work / 'figure.png')
        block = {'type': 'image', 'path': 'figure.png', 'caption': '그림 1. 검체 비교 도식', 'alt': '검체 비교', 'source': {'source': 'lecture.md', 'quote': '그림 1. 검체 비교 도식', 'locator': '그림 1'}}
        self.data['sections'][0]['blocks'].append(block)
        with self.assertRaises(ValueError):
            render_study.validate(self.data, self.work)
        del self.data['include_images']
        render_study.validate(self.data, self.work)
        self.data['include_images'] = True
        render_study.validate(self.data, self.work)
        del block['caption']
        with self.assertRaises(ValueError):
            render_study.validate(self.data, self.work)

    def test_failed_render_preserves_previous_outputs_and_marks_qc_failed(self):
        source = self.work / 'study.json'
        source.write_text(json.dumps(self.data, ensure_ascii=False), encoding='utf-8')
        output = self.work / 'out'
        for suffix in ('.pdf', '.docx'):
            output.with_suffix(suffix).write_bytes(b'previous artifact')
        qa = self.work / 'qa'
        qa.mkdir()
        (qa / 'qc.json').write_text('{"status":"automatic_checks_passed"}', encoding='utf-8')
        argv = ['render_study.py', str(source), '--output', str(output), '--work-dir', str(qa), '--overwrite']
        with patch.object(sys, 'argv', argv), patch.object(render_study, 'render_html_pdf', side_effect=RuntimeError('failure')):
            with self.assertRaises(RuntimeError):
                render_study.main()
        for suffix in ('.pdf', '.docx'):
            self.assertEqual(output.with_suffix(suffix).read_bytes(), b'previous artifact')
        self.assertEqual(json.loads((qa / 'qc.json').read_text(encoding='utf-8'))['status'], 'failed')

    def test_failed_second_publish_restores_previous_pair(self):
        pairs = []
        for suffix in ('pdf', 'docx'):
            fresh, target = self.work / ('new.' + suffix), self.work / ('final.' + suffix)
            fresh.write_bytes(b'new artifact')
            target.write_bytes(b'old artifact')
            pairs.append((fresh, target))
        original_replace = os.replace
        calls = 0
        def fail_second(source, destination):
            nonlocal calls
            calls += 1
            if calls == 2:
                raise OSError('locked Word document')
            return original_replace(source, destination)
        with patch.object(render_study.os, 'replace', side_effect=fail_second):
            with self.assertRaises(OSError):
                render_study.publish_artifacts(pairs, self.work)
        for _, target in pairs:
            self.assertEqual(target.read_bytes(), b'old artifact')

    def test_input_and_original_paths_are_protected(self):
        input_path = self.work / 'study.json'
        self.data['originals'] = ['original.pdf']
        with self.assertRaises(ValueError):
            render_study.protect_sources(self.data, input_path, self.work / 'original', self.work / 'qa')
        with self.assertRaises(ValueError):
            render_study.protect_sources(self.data, input_path, self.work / 'out', self.work)
        render_study.protect_sources(self.data, input_path, self.work / 'out', self.work / 'qa')

    def test_old_pdf_cannot_pass_failed_conversion(self):
        from types import SimpleNamespace
        old_pdf = self.work / 'study.pdf'
        old_pdf.write_bytes(b'previous output' * 20)
        before = old_pdf.read_bytes()
        with patch.object(render_study.subprocess, 'run', return_value=SimpleNamespace(returncode=0, stdout='conversion failed', stderr='')):
            with self.assertRaises(RuntimeError):
                render_study.convert_pdf(self.work / 'study.docx', old_pdf, self.work, 'libreoffice', 'unused')
        self.assertEqual(old_pdf.read_bytes(), before)

    def test_forced_line_breaks_are_rejected(self):
        self.data['sections'][0]['blocks'][0]['runs'][0]['text'] = '잘린\n문장'
        with self.assertRaises(ValueError):
            render_study.validate(self.data, self.work)



if __name__ == '__main__':
    unittest.main()
