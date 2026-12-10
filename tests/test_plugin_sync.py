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

    def test_transcript_study_pdf_allows_images_by_default_and_lecture_only_cards(self):
        study_scripts = SKILLS_DIR / "transcript-study-pdf/scripts"
        sys.path.insert(0, str(study_scripts))
        try:
            spec = spec_from_file_location("lite_render_study", study_scripts / "render_study.py")
            mod = module_from_spec(spec)
            spec.loader.exec_module(mod)

            with TemporaryDirectory() as tmp:
                work = Path(tmp)
                (work / "transcript.md").write_text(
                    "## PART 1\n교수: 표 2는 참고만 하세요.\n## PART 2\n핵심 개념 A.\n",
                    encoding="utf-8",
                )
                (work / "lecture.md").write_text(
                    "<!-- page 1 -->\n핵심 개념 A.\n그림 1. 기전 모식도\n<!-- page 2 -->\n강의록 전용 세부 표 2.\n",
                    encoding="utf-8",
                )
                Image.new("RGB", (320, 180), "#285e70").save(work / "fig1.png")
                data = {
                    "title": "통합 학습 정리",
                    "transcript": "transcript.md",
                    "lecture": "lecture.md",
                    "keywords": [{"runs": [{"text": "개념 A"}],
                                  "grounding": [{"source": "lecture.md", "quote": "핵심 개념 A.", "locator": "p. 1"}]}],
                    "key_summary": [{"runs": [{"text": "핵심 개념 A를 그림과 함께 이해합니다."}],
                                     "grounding": [{"source": "transcript.md", "quote": "핵심 개념 A.", "locator": "PART 2"}]}],
                    "sections": [{
                        "title": "핵심 기전",
                        "blocks": [
                            {"type": "image", "path": "fig1.png", "caption": "그림 1. 기전 모식도 (강의록 p. 1)",
                             "alt": "기전 모식도",
                             "source": {"source": "lecture.md", "quote": "그림 1. 기전 모식도", "locator": "p. 1"}},
                            {"type": "card", "title": "강의록 수록 · 교수 참고/비중 낮음 언급 (p. 2)",
                             "runs": [{"text": "강의록 p. 2의 세부 표 2 내용이며, 교수님께서 참고만 하라고 언급하셨습니다."}]},
                        ],
                    }],
                }
                # Omitting include_images now defaults to allowing active lecture figures.
                mod.validate(data, work)
                # Explicit false still blocks images cleanly.
                data["include_images"] = False
                with self.assertRaises(ValueError):
                    mod.validate(data, work)
        finally:
            sys.path.pop(0)


if __name__ == "__main__":
    unittest.main()
