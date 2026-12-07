"""Generate OfficeIMO's original OpenType layout regression fixtures (fonttools 4.59.2)."""
from pathlib import Path
import sys
from fontTools.feaLib.builder import addOpenTypeFeaturesFromString
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.t2CharStringPen import T2CharStringPen
from fontTools.pens.ttGlyphPen import TTGlyphPen

output = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).parent
cmap = {32: "space", 0x0915: "ka", 0x0919: "nga", 0x0930: "ra", 0x094D: "virama",
        0x0937: "ssa", 0x092C: "ba", 0x0924: "ta", 0x093C: "nukta", 0x0301: "acute",
        0x034F: "cgj", 0x093F: "i", 0x0941: "u", 0x20F0: "asterisk", 0x25CC: "circle"}
indic_order = [".notdef", *cmap.values(), "reph", "composed", "subMark", "ssaAlt", "batta", "initialI", "grave", "kaContext", "viramaMark", "kabatta", "ngabatta"]
cmap[0x0300] = "grave"
marks = {"nukta", "acute", "cgj", "asterisk", "subMark", "u", "grave", "viramaMark"}
blank = {"space", "cgj"}

def save(name, order, characters, features, *, cff=False, required=None):
    font = FontBuilder(1000, isTTF=not cff)
    font.setupGlyphOrder(order)
    font.setupCharacterMap(characters)
    outlines = {}
    widths = {}
    for glyph in order:
        width = 0 if glyph in marks else 200 if glyph in {"i", "initialI"} else 600
        pen = T2CharStringPen(width, None) if cff else TTGlyphPen(None)
        if glyph not in blank:
            pen.moveTo((0, 0))
            pen.lineTo((60, 0))
            pen.lineTo((60, 200))
            pen.lineTo((0, 200))
            pen.closePath()
        outlines[glyph] = pen.getCharString() if cff else pen.glyph()
        widths[glyph] = (width, 0)
    if cff:
        font.setupCFF(name + "-Regular", {}, outlines, {})
    else:
        font.setupGlyf(outlines)
    font.setupHorizontalMetrics(widths)
    font.setupHorizontalHeader(ascent=800, descent=-200)
    font.setupNameTable({"familyName": name, "styleName": "Regular", "psName": name + "-Regular"})
    font.setupOS2(sTypoAscender=800, sTypoDescender=-200, usWinAscent=800, usWinDescent=200)
    font.setupPost()
    font.font.recalcTimestamp = False
    font.font["head"].created = font.font["head"].modified = 3786912000
    addOpenTypeFeaturesFromString(font.font, features)
    if required:
        table = font.font["GSUB"].table
        language = table.ScriptList.ScriptRecord[0].Script.DefaultLangSys
        index = next(i for i, feature in enumerate(table.FeatureList.FeatureRecord)
                     if feature.FeatureTag == required)
        language.FeatureIndex.remove(index)
        language.FeatureCount -= 1
        language.ReqFeatureIndex = index
    font.save(output / (name + (".otf" if cff else ".ttf")))

save("IndicReview", indic_order, cmap, """
languagesystem dev2 dflt;
table GDEF {
    GlyphClassDef [ka nga ra virama ssa ba ta i circle ssaAlt initialI kaContext], [reph composed batta kabatta ngabatta],
        [nukta acute cgj asterisk subMark u grave viramaMark], [];
} GDEF;
lookup Compose {sub ra virama by composed;} Compose;
lookup Reph {sub ra virama by reph;} Reph;
feature ccmp {
    sub ra' lookup Compose virama' nga;
    lookupflag IgnoreMarks;
    sub ba virama' ta by viramaMark;
} ccmp;
feature rphf {sub ra' lookup Reph virama' kaContext;} rphf;
feature akhn {
    lookupflag IgnoreMarks;
    sub ra virama ka' by kaContext;
    sub ka virama' by subMark;
    sub ka ssa' by ssaAlt;
    sub ba ta by batta;
    lookup JoinBatta {
        lookupflag IgnoreMarks;
        sub ka batta by kabatta;
    } JoinBatta;
    lookup JoinNga {
        lookupflag 0;
        sub nga virama batta by ngabatta;
    } JoinNga;
} akhn;
feature init {sub i by initialI;} init;
markClass [nukta acute u asterisk] <anchor 0 0> @mark;
feature mark {
    pos base ka <anchor 130 300> mark @mark;
    pos ligature batta <anchor 100 200> mark @mark
        ligComponent <anchor 300 400> mark @mark
        ligComponent <anchor 700 800> mark @mark;
    pos ligature kabatta <anchor 110 210> mark @mark
        ligComponent <anchor 330 430> mark @mark
        ligComponent <anchor 710 810> mark @mark;
    pos ligature ngabatta <anchor 110 210> mark @mark
        ligComponent <anchor 220 320> mark @mark
        ligComponent <anchor 330 430> mark @mark
        ligComponent <anchor 710 810> mark @mark;
} mark;
""", required="init")

save("LatinSharedMark", [".notdef", "A", "asterisk"], {65: "A", 0x20F0: "asterisk"}, """
languagesystem latn dflt;
table GDEF { GlyphClassDef [A], [], [asterisk], []; } GDEF;
markClass asterisk <anchor 0 0> @mark;
feature mark { pos base A <anchor 130 300> mark @mark; } mark;
""")

save("MixedLatinReview", [".notdef", "space", "f", "i", "ka", "fi"], {32: "space", 102: "f", 105: "i", 0x0915: "ka"}, """
languagesystem latn dflt;
feature liga { sub f i by fi; } liga;
feature kern { pos fi fi -80; } kern;
""", cff=True)
