"""Embed the complete OFL StudyRidi9 TTF without changing document font choices."""
import hashlib
import io
import json
from pathlib import Path
import re
import uuid
from zipfile import ZIP_DEFLATED, ZipFile

from fontTools.ttLib import TTFont
from lxml import etree as ET


FONT_FAMILY = "StudyRidi9"
FONT_PATH = Path(__file__).resolve().parents[1] / "assets/StudyRidi9-Regular.ttf"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"


def q(local):
    return f"{{{W}}}{local}"


def ensure_word_font(work=None):
    """Validate the bundled font; embedding does not require system installation."""
    data = FONT_PATH.read_bytes()
    with TTFont(io.BytesIO(data)) as font:
        if font.sfntVersion != "\x00\x01\x00\x00" or "glyf" not in font or "fvar" in font:
            raise ValueError("StudyRidi9 requires a static TrueType-outline font")
        if font["OS/2"].fsType not in (0, 8, 0x100, 0x108):
            raise ValueError("StudyRidi9 must permit editable font embedding")
        families = {n.toUnicode() for n in font["name"].names if n.nameID in (1, 16)}
        if families != {FONT_FAMILY}:
            raise ValueError("StudyRidi9 family records do not match")
    result = {"family": FONT_FAMILY, "font_path": str(FONT_PATH),
              "sha256": hashlib.sha256(data).hexdigest(), "installed": False,
              "delivery": "complete embedded TrueType font"}
    if work is not None:
        Path(work).mkdir(parents=True, exist_ok=True)
        (Path(work) / "word-font.json").write_text(
            json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return result


def embed_document_font(docx, font_path=FONT_PATH):
    """Embed the regular face in a DOCX in place; preserve its document XML."""
    docx = Path(docx)
    data = Path(font_path).read_bytes()
    if hashlib.sha256(data).hexdigest() != ensure_word_font()["sha256"]:
        raise ValueError("Only the verified bundled StudyRidi9 font can be embedded")
    with TTFont(io.BytesIO(data)) as font:
        if (font.sfntVersion != "\x00\x01\x00\x00" or "glyf" not in font
                or font["OS/2"].fsType not in (0, 8, 0x100, 0x108)):
            raise ValueError("An editable static TrueType font is required")
        os2 = font["OS/2"]
        signature = {"usb0": os2.ulUnicodeRange1, "usb1": os2.ulUnicodeRange2,
                     "usb2": os2.ulUnicodeRange3, "usb3": os2.ulUnicodeRange4,
                     "csb0": os2.ulCodePageRange1, "csb1": os2.ulCodePageRange2}
    with ZipFile(docx) as archive:
        infos = archive.infolist()
        if len({i.filename for i in infos}) != len(infos):
            raise ValueError("Duplicate DOCX ZIP part names are unsupported")
        parts = {i.filename: archive.read(i.filename) for i in infos}
    original_document = parts["word/document.xml"]
    parser = ET.XMLParser(resolve_entities=False, no_network=True)
    parse = lambda b: ET.fromstring(b, parser)
    xml = lambda n: ET.tostring(n, xml_declaration=True, encoding="UTF-8", standalone=True)
    table = parse(parts["word/fontTable.xml"])
    entries = table.findall(q("font"))
    entry = next((n for n in entries if n.get(q("name")) == FONT_FAMILY), None)
    if entry is None:
        entry = ET.SubElement(table, q("font"), {q("name"): FONT_FAMILY})
    for old in list(entry):
        if ET.QName(old).localname in ("notTrueType", "embedRegular", "charset", "family", "pitch", "sig"):
            entry.remove(old)
    ET.SubElement(entry, q("charset"), {q("val"): "81"})
    ET.SubElement(entry, q("family"), {q("val"): "roman"})
    ET.SubElement(entry, q("pitch"), {q("val"): "variable"})
    ET.SubElement(entry, q("sig"), {q(k): f"{v:08X}" for k, v in signature.items()})
    key = uuid.uuid5(uuid.NAMESPACE_URL, "urn:study-font:" + hashlib.sha256(data).hexdigest())
    encoded = bytearray(data)
    for i in range(32):
        encoded[i] ^= key.bytes[::-1][i % 16]
    part = "word/fonts/StudyRidi9-Regular.odttf"
    parts[part] = bytes(encoded)
    rel_name = "word/_rels/fontTable.xml.rels"
    rels = (parse(parts[rel_name]) if rel_name in parts else
            ET.Element(f"{{{P}}}Relationships", nsmap={None: P}))
    matching = [n for n in rels if n.get("Type") == R + "/font"
                and n.get("Target") == "fonts/StudyRidi9-Regular.odttf"
                and n.get("TargetMode") != "External"]
    if matching:
        rid = matching[0].get("Id")
    else:
        used = {n.get("Id") for n in rels}
        rid = "rIdStudyRidi9"
        suffix = 1
        while rid in used:
            rid = f"rIdStudyRidi9{suffix}"
            suffix += 1
        ET.SubElement(rels, f"{{{P}}}Relationship", Id=rid, Type=R + "/font",
                      Target="fonts/StudyRidi9-Regular.odttf")
    ET.SubElement(entry, q("embedRegular"), {f"{{{R}}}id": rid,
                  q("fontKey"): "{" + str(key).upper() + "}", q("subsetted"): "false"})
    order = ("altName", "panose1", "charset", "family", "notTrueType", "pitch", "sig",
             "embedRegular", "embedBold", "embedItalic", "embedBoldItalic")
    entry[:] = sorted(entry, key=lambda n: order.index(ET.QName(n).localname)
                      if ET.QName(n).localname in order else len(order))
    settings = parse(parts["word/settings.xml"])
    for local in ("embedTrueTypeFonts", "embedSystemFonts", "saveSubsetFonts"):
        for old in settings.findall(q(local)):
            settings.remove(old)
    before = {"writeProtection", "view", "zoom", "removePersonalInformation", "removeDateAndTime",
              "doNotDisplayPageBoundaries", "displayBackgroundShape", "printPostScriptOverText",
              "printFractionalCharacterWidth", "printFormsData"}
    index = next((i for i, n in enumerate(settings) if ET.QName(n).localname not in before), len(settings))
    for offset, (local, value) in enumerate((("embedTrueTypeFonts", "true"),
                                            ("embedSystemFonts", "true"),
                                            ("saveSubsetFonts", "false"))):
        settings.insert(index + offset, ET.Element(q(local), {q("val"): value}))
    content = parse(parts["[Content_Types].xml"])
    types = [n for n in content if n.tag == f"{{{CT}}}Default" and n.get("Extension") == "odttf"]
    mime = "application/vnd.openxmlformats-officedocument.obfuscatedFont"
    if types and any(n.get("ContentType") != mime for n in types):
        raise ValueError("Conflicting embedded-font content type")
    if not types:
        ET.SubElement(content, f"{{{CT}}}Default", Extension="odttf", ContentType=mime)
    parts["word/fontTable.xml"], parts[rel_name] = xml(table), xml(rels)
    parts["word/settings.xml"], parts["[Content_Types].xml"] = xml(settings), xml(content)
    temporary = docx.with_suffix(docx.suffix + ".font.tmp")
    if temporary.exists():
        raise ValueError("Font embedding temporary path already exists")
    try:
        with ZipFile(temporary, "w", compression=ZIP_DEFLATED) as archive:
            for info in infos:
                archive.writestr(info, parts.pop(info.filename))
            for name in sorted(parts):
                archive.writestr(name, parts[name])
        with ZipFile(temporary) as archive:
            if archive.read("word/document.xml") != original_document:
                raise ValueError("Font embedding changed document content")
        temporary.replace(docx)
    finally:
        if temporary.exists():
            temporary.unlink()
    return {"family": FONT_FAMILY, "part": part, "subsetted": False,
            "font_sha256": hashlib.sha256(data).hexdigest(), "document_xml_unchanged": True}


def audit_word_pdf_fonts(pdf):
    """Verify Word's temporary PDF font aliases through embedded font programs.

    Return visible supported text that uses an unverified font. Missing symbols
    remain explicit in unsupported_characters; they do not prove substitution
    for characters supplied by StudyRidi9. This does not certify page layout.
    """
    import fitz
    with TTFont(FONT_PATH) as font:
        supported = set(font.getBestCmap())
    normalize = lambda name: re.sub(r"[^a-z0-9]", "", re.sub(r"^[A-Z]{6}\+", "", name).lower())
    programs, unexpected, unsupported, verified_names = {}, [], set(), set()
    visible_verified = 0
    with fitz.open(pdf) as document:
        for page in document:
            aliases = set()
            for row in page.get_fonts(full=True):
                xref, pdf_name = row[0], row[3]
                if xref not in programs:
                    metadata = {"xref": xref, "pdf_name": pdf_name, "postscript_names": [], "verified": False}
                    try:
                        data = document.extract_font(xref)[3]
                        with TTFont(io.BytesIO(data)) as embedded:
                            names = sorted({n.toUnicode() for n in embedded["name"].names if n.nameID == 6})
                            metadata.update(postscript_names=names,
                                            verified=names == [FONT_FAMILY + "-Regular"])
                    except Exception as exc:
                        metadata["read_error"] = type(exc).__name__
                    programs[xref] = metadata
                if programs[xref]["verified"]:
                    aliases.add(normalize(pdf_name))
                    verified_names.add(pdf_name)
            for block in page.get_text("dict")["blocks"]:
                for line in block.get("lines", []):
                    for span in line["spans"]:
                        text = span["text"]
                        unsupported.update(c for c in text if not c.isspace() and ord(c) not in supported)
                        relevant = "".join(c for c in text if not c.isspace() and ord(c) in supported)
                        if relevant and normalize(span["font"]) not in aliases:
                            unexpected.append({"page": page.number + 1, "font": span["font"], "text": relevant})
                        elif relevant:
                            visible_verified += len(relevant)
    return {"family": FONT_FAMILY, "verified_names": sorted(verified_names),
            "font_programs": list(programs.values()), "verified_characters": visible_verified,
            "unverified_visible_spans": unexpected, "unsupported_characters": sorted(unsupported),
            "verified": visible_verified > 0 and not unexpected}
