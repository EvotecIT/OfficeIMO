"""Generate an original CFF1 proof font with default and explicit accent widths."""

from pathlib import Path
import sys
from fontTools.fontBuilder import FontBuilder
from fontTools.misc.psCharStrings import T2CharString

output = Path(sys.argv[1])
glyphs = {
    ".notdef": ["endchar"],
    "A": [50, 0, "rmoveto", 170, 600, 160, 0, 170, -600, -90, 0,
          -100, 360, -110, 0, -100, -360, "rlineto", "endchar"],
    "acute": [0, 0, "rmoveto", 20, 45, 50, 25, 45, 50, "rrcurveto",
              80, 0, -40, -85, -110, -35, "rlineto", "endchar"],
    "Aacute": [20, 220, 620, 65, 194, "endchar"],
    "Aacute.alt": [220, 620, 65, 194, "endchar"],
    "space": [-300, "endchar"],
}
for n in range(80):
    glyphs[f"unused{n:02d}"] = [20, 0, "rmoveto", 0, 400, 400, 0, 0, -400, "rlineto", "endchar"]
builder = FontBuilder(1000, isTTF=False)
builder.setupGlyphOrder(list(glyphs))
builder.setupCharacterMap({32: "space", 65: "A", 0x00C1: "Aacute", 0x0102: "Aacute.alt"})
builder.setupHorizontalMetrics({name: (620 if name == "Aacute" else 300 if name == "space" else 600, 0) for name in glyphs})
builder.setupHorizontalHeader(ascent=900, descent=-200)
builder.setupNameTable({
    "familyName": "OfficeIMO Accent Proof",
    "styleName": "Regular",
    "uniqueFontIdentifier": "OfficeIMO-Accent-Proof-1",
    "fullName": "OfficeIMO Accent Proof Regular",
    "psName": "OfficeIMO-Accent-Proof-Regular",
})
builder.setupOS2(sTypoAscender=900, sTypoDescender=-200, usWinAscent=900, usWinDescent=200)
builder.setupPost()
builder.setupCFF("OfficeIMO-Accent-Proof-Regular",
                 {"FullName": "OfficeIMO Accent Proof Regular", "FamilyName": "OfficeIMO Accent Proof"},
                 {name: T2CharString(program=program) for name, program in glyphs.items()},
                 {"defaultWidthX": 600, "nominalWidthX": 600})
builder.font["head"].created = 3800000000
builder.font["head"].modified = 3800000000
builder.font.recalcTimestamp = False
builder.save(output)
