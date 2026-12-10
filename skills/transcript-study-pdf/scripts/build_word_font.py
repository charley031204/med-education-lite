#!/usr/bin/env python3
"""Build the OFL StudyRidi9 TrueType derivative for editable Word documents.

Requires fontTools. The bundled RIDIBatang-9.otf remains unchanged. Cubic
outlines become quadratic outlines with a maximum approximation error of
0.5 source units before integer coordinate rounding. Advance widths, cmap,
OpenType layout tables, and baseline metrics remain those of the source.
"""

import argparse
import hashlib
import json
from pathlib import Path

import fontTools
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.cu2quPen import Cu2QuPen
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.ttLib import TTFont


FAMILY = "StudyRidi9"
SOURCE_SHA256 = "4be4284b500e69a1124393ce226d2dad6a92752fc1d9c3c5429d1026b7f0972e"
ASSETS = Path(__file__).resolve().parents[1] / "assets"


def build(source, output):
    source, output = Path(source).resolve(), Path(output).resolve()
    if source == output:
        raise ValueError("The derivative must not overwrite the source font")
    digest = hashlib.sha256(source.read_bytes()).hexdigest()
    if digest != SOURCE_SHA256:
        raise ValueError("Source font differs from the reviewed RIDIBatang-9 asset")
    font = TTFont(source, recalcTimestamp=False)
    if "CFF " not in font or "fvar" in font:
        raise ValueError("A static CFF source is required")
    glyph_set = font.getGlyphSet()
    glyphs = {}
    for name in font.getGlyphOrder():
        pen = TTGlyphPen(glyph_set)
        glyph_set[name].draw(Cu2QuPen(pen, max_err=0.5, reverse_direction=True))
        glyphs[name] = pen.glyph()
    del font["CFF "]
    # FFTM is a FontForge source timestamp, not part of the derivative.
    if "FFTM" in font:
        del font["FFTM"]
    font.sfntVersion = "\x00\x01\x00\x00"
    builder = FontBuilder(font=font, isTTF=True)
    builder.isTTF = True
    builder.setupGlyf(glyphs)
    builder.setupMaxp()
    font["post"].formatType = 3.0
    names = {
        1: FAMILY, 2: "Regular", 3: "StudyRidi9-Regular-1.000",
        4: FAMILY + " Regular", 5: "Version 1.000", 6: FAMILY + "-Regular",
        13: "Licensed under the SIL Open Font License, Version 1.1.",
        14: "https://openfontlicense.org/documents/OFL.txt", 16: FAMILY,
        17: "Regular",
    }
    # Replace every localized family/face record. Retain original credits.
    font["name"].names = [n for n in font["name"].names if n.nameID not in names]
    for name_id, value in names.items():
        for platform, encoding, language in ((1, 0, 0), (3, 1, 0x409), (3, 1, 0x412)):
            font["name"].setName(value, name_id, platform, encoding, language)
    font["head"].macStyle = 0
    # CFF hints do not become TrueType instructions. Quadratic control bounds
    # can differ from the preserved sidebearings, so clear the xMin=lsb flag.
    font["head"].flags &= ~0x1E
    font["OS/2"].fsSelection = 0x40
    font["OS/2"].usWeightClass = 400
    output.parent.mkdir(parents=True, exist_ok=True)
    font.save(output, reorderTables=True)
    font.close()
    return {"family": FAMILY, "source_sha256": digest,
            "output_sha256": hashlib.sha256(output.read_bytes()).hexdigest(),
            "fonttools_version": fontTools.__version__, "glyphs": len(glyphs),
            "cu2qu_max_err": 0.5, "integer_coordinate_rounding": True}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, default=ASSETS / "RIDIBatang-9.otf")
    parser.add_argument("--output", type=Path, default=ASSETS / "StudyRidi9-Regular.ttf")
    args = parser.parse_args()
    print(json.dumps(build(args.source, args.output), ensure_ascii=False))


if __name__ == "__main__":
    main()
