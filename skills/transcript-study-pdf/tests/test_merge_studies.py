"""PDF merge regressions: preserved pages, reviewed grouping, and protected paths."""
import copy
import io
import json
import os
from importlib.util import module_from_spec, spec_from_file_location
from pathlib import Path
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from unittest.mock import patch

import fitz
from PIL import Image

SKILL = Path(__file__).resolve().parents[1]
SPEC = spec_from_file_location('transcript_study_pdf_merge', SKILL / 'scripts/merge_studies.py')
merge = module_from_spec(SPEC)
SPEC.loader.exec_module(merge)


class MergeTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name).resolve()
        self.manifest = self.root / 'merge.json'
        self.work = self.root / 'work'
        self.output = self.root / 'merged.pdf'
        self.make_pdf(self.root / 'one.pdf', ['FIRST PAGE', 'SECOND PAGE'])
        self.make_pdf(self.root / 'two.pdf', ['THIRD PAGE'])
        (self.root / 'questions.md').write_text('Reviewed booklet CHEM-2026', encoding='utf-8')
        (self.root / 'lecture.docx').write_bytes(b'editable Word remains unchanged')
        self.data = {'originals': ['lecture.docx'], 'groups': [{
            'group_id': 'chemistry', 'yama': 'questions.md',
            'grouping_basis': 'Booklet CHEM-2026 covers both reviewed lectures.',
            'output': 'merged.pdf', 'lectures': [
                {'title': '임상화학 1', 'pdf': 'one.pdf'},
                {'title': '임상화학 2', 'pdf': 'two.pdf'}]}]}
        self.save_manifest()

    def make_pdf(self, path, texts):
        png = io.BytesIO()
        Image.new('RGB', (13, 11), '#239987').save(png, format='PNG')
        with fitz.open() as document:
            for index, text in enumerate(texts):
                page = document.new_page(width=250 + index * 20, height=310 + index * 10)
                page.insert_text((20, 30), text)
                page.draw_rect(fitz.Rect(20, 45, 150, 75), color=(0, 0, 1), fill=(1, 0.8, 0))
                page.insert_image(fitz.Rect(30, 100, 160, 210), stream=png.getvalue())
                if index:
                    page.set_rotation(90)
            document.set_toc([[1, 'Existing component outline', 1]])
            document.save(path)

    def save_manifest(self):
        self.manifest.write_text(json.dumps(self.data, ensure_ascii=False), encoding='utf-8')

    def assert_rejected(self):
        self.save_manifest()
        with self.assertRaises(ValueError):
            merge.run(self.manifest, self.work, overwrite=True)
        self.assertFalse(self.work.exists())

    def test_real_merge_preserves_order_bookmarks_text_images_and_pixels(self):
        source_hashes = {path.name: merge.sha(path) for path in self.root.iterdir() if path.is_file()}
        report = merge.run(self.manifest, self.work)
        self.assertEqual(report['status'], 'passed', report)
        self.assertTrue(report['inputs_unchanged'])
        self.assertEqual(report['inputs_sha256_before'], report['inputs_sha256_after'])
        entry = report['groups'][0]
        self.assertTrue(entry['published'])
        self.assertEqual(entry['pages'], 3)
        self.assertEqual(entry['bookmarks'], [[1, '임상화학 1', 1], [1, '임상화학 2', 3]])
        self.assertEqual(entry['pdf_sha256'], merge.sha(self.output))
        self.assertTrue(all(check['text_equal'] and check['size_equal'] and check['pixels_equal'] for check in entry['page_checks']))
        self.assertEqual(len(list(Path(entry['render_dir']).glob('page-*.png'))), 3)
        with fitz.open(self.output) as merged:
            self.assertEqual([page.get_text().strip() for page in merged], ['FIRST PAGE', 'SECOND PAGE', 'THIRD PAGE'])
            self.assertTrue(all(page.get_images() for page in merged))
        self.assertEqual(source_hashes, {name: merge.sha(self.root / name) for name in source_hashes})
        self.assertEqual(json.loads((self.work / 'qc.json').read_text(encoding='utf-8')), report)

    def test_single_lecture_is_supported(self):
        self.data['groups'][0]['lectures'] = [self.data['groups'][0]['lectures'][1]]
        self.save_manifest()
        report = merge.run(self.manifest, self.work)
        self.assertEqual(report['status'], 'passed')
        self.assertEqual(report['groups'][0]['bookmarks'], [[1, '임상화학 2', 1]])

    def test_different_reviewed_groups_remain_separate(self):
        second = copy.deepcopy(self.data['groups'][0])
        second.update(group_id='another-booklet', output='other.pdf', yama='other-questions.md',
                      grouping_basis='A separate reviewed booklet with the same lecture word.')
        second['lectures'] = [second['lectures'][1]]
        (self.root / 'other-questions.md').write_text('Separate booklet', encoding='utf-8')
        self.data['groups'].append(second)
        self.save_manifest()
        report = merge.run(self.manifest, self.work)
        self.assertEqual(report['status'], 'passed', report)
        self.assertEqual([entry['pages'] for entry in report['groups']], [3, 1])

    def test_grouping_basis_is_required(self):
        del self.data['groups'][0]['grouping_basis']
        self.assert_rejected()

    def test_component_and_original_outputs_are_protected_with_overwrite(self):
        for source in ('one.pdf', 'two.pdf', 'original.pdf'):
            with self.subTest(source=source):
                (self.root / 'original.pdf').write_bytes(b'original PDF bytes')
                self.data['originals'] = ['original.pdf']
                self.data['groups'][0]['output'] = source
                before = (self.root / source).read_bytes()
                self.assert_rejected()
                self.assertEqual((self.root / source).read_bytes(), before)

    def test_output_equal_to_yama_pdf_is_protected(self):
        self.data['groups'][0]['yama'] = 'one.pdf'
        self.data['groups'][0]['output'] = 'one.pdf'
        self.assert_rejected()

    def test_all_declared_outputs_are_checked_before_writing(self):
        second = copy.deepcopy(self.data['groups'][0])
        second['group_id'] = 'duplicate-destination'
        self.data['groups'].append(second)
        self.assert_rejected()
        self.assertFalse(self.output.exists())
        second['output'] = 'one.pdf'
        self.assert_rejected()

    def test_output_ancestor_conflict_is_rejected(self):
        second = copy.deepcopy(self.data['groups'][0])
        second.update(group_id='nested-destination', output='merged.pdf/second.pdf')
        self.data['groups'].append(second)
        self.assert_rejected()

    def test_work_cannot_contain_inputs_or_outputs(self):
        with self.assertRaises(ValueError):
            merge.run(self.manifest, self.root, overwrite=True)
        self.data['groups'][0]['output'] = 'work/output.pdf'
        self.assert_rejected()
        self.data['groups'][0]['output'] = 'work'
        self.assert_rejected()

    def test_hardlink_aliases_are_protected(self):
        for name in ('alias.pdf', 'work/qc.json'):
            with self.subTest(name=name):
                alias = self.root / name
                alias.parent.mkdir(exist_ok=True)
                try:
                    os.link(self.root / 'one.pdf', alias)
                except OSError as error:
                    self.skipTest(f'Hardlinks unavailable: {error}')
                before = merge.sha(alias)
                if name == 'alias.pdf':
                    self.data['groups'][0]['output'] = name
                else:
                    self.data['groups'][0]['output'] = 'merged.pdf'
                self.save_manifest()
                with self.assertRaises(ValueError):
                    merge.run(self.manifest, self.work, overwrite=True)
                self.assertEqual(merge.sha(alias), before)

    def test_existing_output_requires_overwrite(self):
        self.output.write_bytes(b'previous output')
        with self.assertRaises(ValueError):
            merge.run(self.manifest, self.work)
        self.assertEqual(self.output.read_bytes(), b'previous output')
        self.assertFalse(self.work.exists())

    def test_existing_qc_requires_overwrite(self):
        self.work.mkdir()
        qc = self.work / 'qc.json'
        qc.write_bytes(b'previous QC')
        with self.assertRaises(ValueError):
            merge.run(self.manifest, self.work)
        self.assertEqual(qc.read_bytes(), b'previous QC')
        self.assertFalse(self.output.exists())

    def test_actual_page_and_bookmark_changes_fail_verification(self):
        actual_merge = merge.merge_pdf
        for change, issue in [('text', 'text_equal'), ('size', 'size_equal'),
                              ('pixels', 'pixels_equal'), ('bookmarks', 'bookmark'),
                              ('pages', 'Page count')]:
            with self.subTest(change=change):
                self.output.write_bytes(b'previous output')

                def alter_pdf(lectures, target):
                    actual_merge(lectures, target)
                    altered = target.with_name('altered.pdf')
                    with fitz.open(target) as document:
                        if change == 'text':
                            document[0].insert_text((20, 90), 'UNEXPECTED TEXT')
                        elif change == 'size':
                            document[0].set_rotation(90)
                        elif change == 'pixels':
                            document[0].draw_rect(fitz.Rect(40, 130, 80, 180), fill=(1, 0, 0))
                        elif change == 'bookmarks':
                            document.set_toc([[1, 'Wrong title and start', 2]])
                        else:
                            document.new_page()
                        document.save(altered)
                    os.replace(altered, target)

                with patch.object(merge, 'merge_pdf', side_effect=alter_pdf):
                    report = merge.run(self.manifest, self.root / (change + '-work'), overwrite=True)
                self.assertEqual(report['status'], 'failed')
                self.assertTrue(any(issue in problem for problem in report['groups'][0]['issues']))
                self.assertFalse(report['groups'][0]['published'])
                self.assertEqual(self.output.read_bytes(), b'previous output')

    def test_failed_verification_preserves_all_existing_outputs(self):
        self.output.write_bytes(b'previous first output')
        second = copy.deepcopy(self.data['groups'][0])
        second.update(group_id='second', output='other.pdf')
        self.data['groups'].append(second)
        other = self.root / 'other.pdf'
        other.write_bytes(b'previous second output')
        self.save_manifest()
        actual_verify = merge.verify_pdf

        def fail_second(target, lectures, render_dir):
            result = actual_verify(target, lectures, render_dir)
            if target.name == 'group-002.pdf':
                result['issues'].append('Injected preservation failure')
            return result

        with patch.object(merge, 'verify_pdf', side_effect=fail_second):
            report = merge.run(self.manifest, self.work, overwrite=True)
        self.assertEqual(report['status'], 'failed')
        self.assertTrue(report['inputs_unchanged'])
        self.assertFalse(any(entry['published'] for entry in report['groups']))
        self.assertEqual(self.output.read_bytes(), b'previous first output')
        self.assertEqual(other.read_bytes(), b'previous second output')

    def test_changed_component_requires_regeneration_and_refreshes_hashes(self):
        first = merge.run(self.manifest, self.work)
        self.assertEqual(first['status'], 'passed')
        old_hash = first['groups'][0]['pdf_sha256']
        corrected = self.root / 'corrected.pdf'
        self.make_pdf(corrected, ['CORRECTED THIRD PAGE'])
        os.replace(corrected, self.root / 'two.pdf')
        report = merge.run(self.manifest, self.work, overwrite=True)
        self.assertEqual(report['status'], 'passed', report)
        self.assertNotEqual(report['groups'][0]['pdf_sha256'], old_hash)
        component = str(self.root / 'two.pdf')
        self.assertNotEqual(first['inputs_sha256_before'][component], report['inputs_sha256_before'][component])
        with fitz.open(self.output) as merged:
            self.assertEqual(merged[2].get_text().strip(), 'CORRECTED THIRD PAGE')

    def test_publication_failure_restores_all_previous_outputs(self):
        self.output.write_bytes(b'previous first output')
        second = copy.deepcopy(self.data['groups'][0])
        second.update(group_id='second', output='other.pdf')
        self.data['groups'].append(second)
        other = self.root / 'other.pdf'
        other.write_bytes(b'previous second output')
        self.save_manifest()
        actual_replace = os.replace

        def fail_second(source, destination):
            if destination == other:
                raise PermissionError('Injected locked output')
            return actual_replace(source, destination)

        with patch.object(merge.os, 'replace', side_effect=fail_second):
            report = merge.run(self.manifest, self.work, overwrite=True)
        self.assertEqual(report['status'], 'failed')
        self.assertFalse(any(entry['published'] for entry in report['groups']))
        self.assertTrue(report['groups'][0]['publication_rolled_back'])
        self.assertEqual(self.output.read_bytes(), b'previous first output')
        self.assertEqual(other.read_bytes(), b'previous second output')

    def test_publication_failure_retracts_new_outputs_without_deleting_pdf(self):
        second = copy.deepcopy(self.data['groups'][0])
        second.update(group_id='second', output='other.pdf')
        self.data['groups'].append(second)
        self.save_manifest()
        actual_replace = os.replace

        def fail_second(source, destination):
            if destination == self.root / 'other.pdf':
                raise PermissionError('Injected locked output')
            return actual_replace(source, destination)

        with patch.object(merge.os, 'replace', side_effect=fail_second):
            report = merge.run(self.manifest, self.work)
        self.assertEqual(report['status'], 'failed')
        self.assertFalse(self.output.exists())
        self.assertTrue(report['groups'][0]['publication_rolled_back'])
        self.assertTrue(Path(report['groups'][0]['staged_pdf']).is_file())
        self.assertTrue(list(self.root.glob('.merged-*.pdf')))

    def test_input_change_during_publication_restores_previous_output(self):
        self.output.write_bytes(b'previous output')
        actual_replace = os.replace

        def change_input(source, destination):
            result = actual_replace(source, destination)
            (self.root / 'questions.md').write_text('Changed during publication', encoding='utf-8')
            return result

        with patch.object(merge.os, 'replace', side_effect=change_input):
            report = merge.run(self.manifest, self.work, overwrite=True)
        self.assertEqual(report['status'], 'failed')
        self.assertFalse(report['inputs_unchanged'])
        self.assertFalse(report['groups'][0]['published'])
        self.assertTrue(report['groups'][0]['publication_rolled_back'])
        self.assertEqual(self.output.read_bytes(), b'previous output')

    def test_input_change_during_merge_blocks_publication(self):
        self.output.write_bytes(b'previous output')
        actual_verify = merge.verify_pdf

        def change_input(target, lectures, render_dir):
            result = actual_verify(target, lectures, render_dir)
            (self.root / 'questions.md').write_text('Changed while merging', encoding='utf-8')
            return result

        with patch.object(merge, 'verify_pdf', side_effect=change_input):
            report = merge.run(self.manifest, self.work, overwrite=True)
        self.assertEqual(report['status'], 'failed')
        self.assertFalse(report['inputs_unchanged'])
        self.assertFalse(report['groups'][0]['published'])
        self.assertEqual(self.output.read_bytes(), b'previous output')

    def test_cli_reports_verification_without_exposing_page_text(self):
        stdout = io.StringIO()
        argv = ['merge_studies.py', str(self.manifest), '--work-dir', str(self.work)]
        with patch.object(sys, 'argv', argv), redirect_stdout(stdout):
            self.assertEqual(merge.main(), 0)
        self.assertNotIn('FIRST PAGE', stdout.getvalue())
        self.assertEqual(json.loads(stdout.getvalue())['status'], 'passed')


if __name__ == '__main__':
    unittest.main()
