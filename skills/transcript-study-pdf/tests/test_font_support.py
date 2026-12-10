"""Portable font packaging checks; actual Word rendering is verified separately."""
import hashlib
from importlib.util import module_from_spec, spec_from_file_location
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
import uuid
from zipfile import ZipFile

from docx import Document
from fontTools.ttLib import TTFont
from lxml import etree as ET


SKILL = Path(__file__).resolve().parents[1]
SPEC = spec_from_file_location("transcript_font_support", SKILL / "scripts/font_support.py")
fonts = module_from_spec(SPEC)
SPEC.loader.exec_module(fonts)


def package_parts(path):
    with ZipFile(path) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


class FontSupportTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory(prefix="study-font-test-")
        self.addCleanup(directory.cleanup)
        self.work = Path(directory.name)
        self.docx = self.work / "editable.docx"
        document = Document()
        document.add_paragraph("검체 검사와 StudyRidi9 123")
        document.save(self.docx)
        self.original_parts = package_parts(self.docx)

    def test_complete_font_is_recoverable_with_korean_signature(self):
        fonts.embed_document_font(self.docx)
        parts = package_parts(self.docx)
        table = ET.fromstring(parts["word/fontTable.xml"])
        entry = table.find(f"{fonts.q('font')}[@{fonts.q('name')}='StudyRidi9']")
        self.assertIsNotNone(entry)
        self.assertEqual(entry.find(fonts.q("charset")).get(fonts.q("val")), "81")
        with TTFont(fonts.FONT_PATH) as font:
            os2 = font["OS/2"]
            signature = {"usb0": os2.ulUnicodeRange1, "usb1": os2.ulUnicodeRange2,
                         "usb2": os2.ulUnicodeRange3, "usb3": os2.ulUnicodeRange4,
                         "csb0": os2.ulCodePageRange1, "csb1": os2.ulCodePageRange2}
        self.assertEqual(dict(entry.find(fonts.q("sig")).attrib),
                         {fonts.q(key): f"{value:08X}" for key, value in signature.items()})
        slot = entry.find(fonts.q("embedRegular"))
        self.assertEqual(slot.get(fonts.q("subsetted")), "false")
        rid = slot.get(f"{{{fonts.R}}}id")
        relationships = ET.fromstring(parts["word/_rels/fontTable.xml.rels"])
        relationship = next(node for node in relationships if node.get("Id") == rid)
        self.assertEqual(relationship.get("Type"), fonts.R + "/font")
        encoded = bytearray(parts["word/" + relationship.get("Target")])
        key = uuid.UUID(slot.get(fonts.q("fontKey")))
        for index in range(32):
            encoded[index] ^= key.bytes[::-1][index % 16]
        self.assertEqual(bytes(encoded), fonts.FONT_PATH.read_bytes())
        self.assertEqual(parts["word/document.xml"], self.original_parts["word/document.xml"])
        settings = ET.fromstring(parts["word/settings.xml"])
        self.assertEqual(settings.find(fonts.q("embedTrueTypeFonts")).get(fonts.q("val")), "true")
        self.assertEqual(settings.find(fonts.q("saveSubsetFonts")).get(fonts.q("val")), "false")

    def test_repeat_embedding_preserves_parts_and_relationship_count(self):
        fonts.embed_document_font(self.docx)
        once = package_parts(self.docx)
        fonts.embed_document_font(self.docx)
        twice = package_parts(self.docx)
        self.assertEqual(once, twice)
        relationships = ET.fromstring(twice["word/_rels/fontTable.xml.rels"])
        targets = [node for node in relationships if node.get("Target") == "fonts/StudyRidi9-Regular.odttf"]
        self.assertEqual(len(targets), 1)
        self.assertEqual(twice["word/document.xml"], self.original_parts["word/document.xml"])

    def test_foreign_font_is_rejected_without_changing_document(self):
        before = self.docx.read_bytes()
        with self.assertRaisesRegex(ValueError, "verified bundled"):
            fonts.embed_document_font(self.docx, SKILL / "assets/RIDIBatang-9.otf")
        self.assertEqual(self.docx.read_bytes(), before)

    def test_preview_only_font_is_rejected_even_if_selected_as_bundled(self):
        restricted = self.work / "preview-only.ttf"
        with TTFont(fonts.FONT_PATH, recalcTimestamp=False) as font:
            font["OS/2"].fsType = 4
            font.save(restricted)
        before = self.docx.read_bytes()
        with patch.object(fonts, "FONT_PATH", restricted):
            with self.assertRaisesRegex(ValueError, "editable font embedding"):
                fonts.embed_document_font(self.docx, restricted)
        self.assertEqual(self.docx.read_bytes(), before)

    def test_derivative_keeps_source_cmap_and_metrics_by_glyph_id(self):
        source_path = SKILL / "assets/RIDIBatang-9.otf"
        self.assertEqual(hashlib.sha256(source_path.read_bytes()).hexdigest(),
                         "4be4284b500e69a1124393ce226d2dad6a92752fc1d9c3c5429d1026b7f0972e")
        with TTFont(source_path) as source, TTFont(fonts.FONT_PATH) as derived:
            source_order, derived_order = source.getGlyphOrder(), derived.getGlyphOrder()
            self.assertEqual(len(source_order), len(derived_order))
            self.assertEqual({code: source.getGlyphID(name) for code, name in source.getBestCmap().items()},
                             {code: derived.getGlyphID(name) for code, name in derived.getBestCmap().items()})
            for table in ("hmtx", "vmtx"):
                self.assertEqual([source[table][name] for name in source_order],
                                 [derived[table][name] for name in derived_order])
            for table, attributes in {
                "head": ("unitsPerEm",),
                "hhea": ("ascent", "descent", "lineGap"),
                "vhea": ("ascent", "descent", "lineGap"),
                "OS/2": ("sTypoAscender", "sTypoDescender", "sTypoLineGap", "usWinAscent", "usWinDescent"),
            }.items():
                for attribute in attributes:
                    with self.subTest(table=table, attribute=attribute):
                        self.assertEqual(getattr(source[table], attribute), getattr(derived[table], attribute))

    def test_pdf_audit_detects_supported_text_using_fallback(self):
        import fitz
        pdf = self.work / "mixed-fonts.pdf"
        with fitz.open() as document:
            page = document.new_page()
            page.insert_font(fontname="Study", fontfile=str(fonts.FONT_PATH))
            page.insert_text((72, 72), "Study ABC", fontname="Study")
            document.save(pdf)
        verified = fonts.audit_word_pdf_fonts(pdf)
        self.assertTrue(verified["verified"])
        self.assertGreater(verified["verified_characters"], 0)
        with fitz.open(pdf) as document:
            document[0].insert_text((72, 100), "Fallback ABC", fontname="helv")
            document.save(self.work / "with-fallback.pdf")
        rejected = fonts.audit_word_pdf_fonts(self.work / "with-fallback.pdf")
        self.assertFalse(rejected["verified"])
        self.assertEqual([span["text"] for span in rejected["unverified_visible_spans"]], ["FallbackABC"])


if __name__ == "__main__":
    unittest.main()
