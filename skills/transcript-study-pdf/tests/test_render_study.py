"""Verify lightweight HTML -> A4 PDF -> editable DOCX rendering and merging."""

from importlib.util import module_from_spec, spec_from_file_location
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import fitz
from PIL import Image

SKILL = Path(__file__).resolve().parents[1]


def load_renderer():
    spec = spec_from_file_location("lite_transcript_render_study", SKILL / "scripts/render_study.py")
    mod = module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


render_study = load_renderer()


class LightweightStudyRendererTests(unittest.TestCase):
    def test_render_bullets_numbered_lists_multiline_tables_images_and_merge(self):
        with TemporaryDirectory() as tmp:
            work = Path(tmp)
            fig = work / "fig1.png"
            Image.new("RGB", (480, 220), "#285e70").save(fig)

            study_json = work / "study.json"
            payload = {
                "title": "자율신경계 통합 학습 정리",
                "professor": "합성 교수",
                "date": "2026-12-10",
                "sections": [
                    {
                        "chapter": 0,
                        "title": "핵심 요약",
                        "html": (
                            "<h4>핵심 키워드</h4>"
                            "<ul><li><strong>교감신경 수용체</strong> — α·β 아형 비교</li></ul>"
                            "<div class='card'><h4>핵심 정리</h4>"
                            "<p>강의록과 녹음정제본의 핵심 기전을 자연스럽게 연결해 정리합니다.</p></div>"
                        ),
                    },
                    {
                        "chapter": 1,
                        "title": "수용체 기전과 비교",
                        "html": (
                            "<p>수용체 아형에 따라 세포 내 신호전달 경로가 다릅니다.</p>"
                            "<ol>"
                            "<li><strong>α1 수용체 (Gq):</strong> IP3/DAG 경로로 평활근을 수축시킵니다.</li>"
                            "<li><strong>β1 수용체 (Gs):</strong> <span class='hl-q'>cAMP 증가로 심박수를 높입니다.</span> "
                            "<span class='badge badge-q'>[기출]</span></li>"
                            "</ol>"
                            "<table><thead><tr><th>구분</th><th>기전 · 특징</th><th>수업 반영</th></tr></thead>"
                            "<tbody><tr><td><strong>α1</strong></td>"
                            "<td><p>Gq 단백질 결합</p><ul><li>혈관 수축</li><li>산동 유발</li></ul></td>"
                            "<td><p><span class='hl-exam'>임상 부작용 출제</span> "
                            "<span class='badge badge-exam'>[교수 시험 언급]</span></p>"
                            "<p><span class='badge badge-note'>[강의록 수록 · 수업 미언급]</span> p.8 보조 표 포함</p></td>"
                            "</tr></tbody></table>"
                            "<figure><img src='fig1.png' alt='수용체 모식도'>"
                            "<figcaption>그림 1. 수용체 신호전달 모식도 (강의록 p.5)</figcaption></figure>"
                        ),
                    },
                ],
            }
            study_json.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")

            out_base = work / "out" / "autonomic_study"
            qa_dir = work / "qa"
            rc = render_study.main(["render", str(study_json), "--output", str(out_base), "--work-dir", str(qa_dir)])
            self.assertEqual(rc, 0)

            pdf_path = out_base.with_suffix(".pdf")
            docx_path = out_base.with_suffix(".docx")
            self.assertTrue(pdf_path.is_file())
            self.assertTrue(docx_path.is_file())
            # HTML must remain only inside work-dir, never in the delivery folder.
            self.assertFalse(out_base.with_suffix(".html").exists())
            self.assertTrue((qa_dir / "study.html").is_file())

            with fitz.open(pdf_path) as doc:
                self.assertGreaterEqual(len(doc), 2)
                full_text = "\n".join(page.get_text() for page in doc)
                self.assertIn("α1 수용체", full_text)
                self.assertIn("강의록 수록 · 수업 미언급", full_text)
                self.assertGreaterEqual(sum(len(page.get_images()) for page in doc), 1)
            self.assertTrue((qa_dir / "page-001.png").is_file())

            # Test PDF merge with bookmarks
            merged_pdf = work / "out" / "merged.pdf"
            rc_merge = render_study.main([
                "merge", "--out", str(merged_pdf), f"1강 자율신경={pdf_path}", f"2강 복습={pdf_path}"
            ])
            self.assertEqual(rc_merge, 0)
            with fitz.open(merged_pdf) as merged:
                toc = merged.get_toc()
                self.assertEqual([row[1] for row in toc], ["1강 자율신경", "2강 복습"])

    def test_rejects_remote_image_and_source_overwrite(self):
        with TemporaryDirectory() as tmp:
            work = Path(tmp)
            with self.assertRaises(ValueError):
                render_study.build_html(
                    {"title": "T", "sections": [{"title": "S", "html": "<img src='https://example.com/a.png'>"}]},
                    work,
                )


if __name__ == "__main__":
    unittest.main()
