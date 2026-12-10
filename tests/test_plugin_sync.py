"""Validate plugin layout, manifests, Python syntax, SKILL.md links, and Lite upgrades."""

from importlib.util import module_from_spec, spec_from_file_location
import json
from pathlib import Path
import py_compile
import re
import sys
from tempfile import TemporaryDirectory
import unittest

from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
SKILLS_DIR = ROOT / "skills"
EXPECTED_SKILLS = sorted([
    "pdf-to-rawmd",
    "yama-chapter-word",
    "med-transcript-polish",
    "transcript-study-pdf",
    "yama-word-obsidian",
    "yama-question-answer",
])
LINK_RE = re.compile(r"\[[^\]]+\]\(([^)#\s]+)(?:#[^)]+)?\)")


class PluginSyncTests(unittest.TestCase):
    def test_exact_six_skills_present(self):
        actual = sorted(p.name for p in SKILLS_DIR.iterdir() if p.is_dir())
        self.assertEqual(actual, EXPECTED_SKILLS)
        for name in EXPECTED_SKILLS:
            self.assertTrue((SKILLS_DIR / name / "SKILL.md").is_file(), f"Missing SKILL.md for {name}")

    def test_manifests_valid_and_version_aligned(self):
        root_manifest = json.loads((ROOT / "plugin.json").read_text(encoding="utf-8"))
        claude_manifest = json.loads((ROOT / ".claude-plugin/plugin.json").read_text(encoding="utf-8"))
        marketplace = json.loads((ROOT / ".claude-plugin/marketplace.json").read_text(encoding="utf-8"))
        version = root_manifest.get("version")
        self.assertTrue(isinstance(version, str) and re.fullmatch(r"\d+\.\d+\.\d+", version), version)
        self.assertEqual(claude_manifest.get("version"), version)
        self.assertEqual(marketplace["plugins"][0].get("version"), version)

    def test_all_python_scripts_compile(self):
        py_files = sorted(SKILLS_DIR.rglob("*.py"))
        self.assertGreater(len(py_files), 15)
        for py_file in py_files:
            with self.subTest(path=str(py_file.relative_to(ROOT))):
                py_compile.compile(str(py_file), doraise=True)

    def test_skill_markdown_relative_links_resolve(self):
        for name in EXPECTED_SKILLS:
            skill_md = SKILLS_DIR / name / "SKILL.md"
            text = skill_md.read_text(encoding="utf-8")
            for target in LINK_RE.findall(text):
                if target.startswith(("http://", "https://", "mailto:", "file://")):
                    continue
                resolved = (skill_md.parent / target).resolve()
                with self.subTest(skill=name, link=target):
                    self.assertTrue(resolved.exists(), f"{skill_md}: broken link {target}")

    def test_qa_skill_has_no_removed_lite_dependencies(self):
        qa_dir = SKILLS_DIR / "yama-question-answer"
        for path in qa_dir.rglob("*"):
            if path.is_file() and path.suffix in (".md", ".py"):
                content = path.read_text(encoding="utf-8")
                for removed in ("obsidian_bank", "build_yama_docx", "yama_bank"):
                    self.assertNotIn(removed, content, f"{path} still references {removed}")

    def test_transcript_study_pdf_lightweight_html_builder_supports_lists_tables_and_images(self):
        study_scripts = SKILLS_DIR / "transcript-study-pdf/scripts"
        spec = spec_from_file_location("lite_render_study", study_scripts / "render_study.py")
        mod = module_from_spec(spec)
        spec.loader.exec_module(mod)

        with TemporaryDirectory() as tmp:
            work = Path(tmp)
            Image.new("RGB", (320, 180), "#285e70").save(work / "fig1.png")
            data = {
                "title": "통합 학습 정리",
                "professor": "합성 교수",
                "sections": [{
                    "chapter": 1,
                    "title": "핵심 기전",
                    "html": (
                        "<p>자연스러운 설명 문단입니다.</p>"
                        "<ul><li>불릿 항목</li></ul>"
                        "<ol><li>번호 항목 1</li><li>번호 항목 2</li></ol>"
                        "<table><thead><tr><th>항목</th><th>내용</th></tr></thead>"
                        "<tbody><tr><td>A</td><td><p>첫 줄</p><ul><li>둘째 줄</li></ul></td></tr></tbody></table>"
                        "<figure><img src='fig1.png' alt='기전 모식도'><figcaption>그림 1</figcaption></figure>"
                        "<div class='card'><h4><span class='badge badge-note'>[강의록 수록 · 수업 미언급]</span> p.2</h4>"
                        "<p>강의록 전용 내용입니다.</p></div>"
                    ),
                }],
            }
            html, embedded = mod.build_html(data, work)
            self.assertEqual(len(embedded), 1)
            self.assertIn("data:image/png;base64,", html)
            self.assertIn("<ol><li>번호 항목 1</li>", html)
            self.assertIn("강의록 수록 · 수업 미언급", html)


if __name__ == "__main__":
    unittest.main()
