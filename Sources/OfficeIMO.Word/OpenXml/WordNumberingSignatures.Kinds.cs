using System.Xml.Linq;

namespace OfficeIMO.Word.OpenXml;

internal static partial class WordNumberingSignatures {
    private const int UnknownKind = -1;
    private const int AbstractNumKind = 0;
    private const int NumKind = 1;
    private const int LevelKind = 2;
    private const int LevelOverrideKind = 10;
    private static readonly XNamespace MarkupCompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly XNamespace DateUtcNamespace = "http://schemas.microsoft.com/office/word/2023/wordml/word16du";
    private static readonly string[] NoNames = Array.Empty<string>();
    private static readonly int[] NoKinds = Array.Empty<int>();

    /// <summary>
    /// The elements a numbering definition can hold: each one's name, the attributes it knows in the order the signature
    /// text writes them, and the elements it can hold. Every name is in the WordprocessingML namespace, except attributes
    /// written with a prefix. The order is the one the signature text has always used, from the Open XML SDK 3.5 schema
    /// metadata the comparer read numbering through, so it stays as it is.
    /// </summary>
    private static readonly NumberingKind[] NumberingKinds = {
        /* 0 */ new("abstractNum", new[] { "abstractNumId" }, new[] { 2, 3, 4, 5, 6, 7, 8 }),
        /* 1 */ new("num", new[] { "numId", "durableId" }, new[] { 9, 10 }),
        /* 2 */ new("lvl", new[] { "ilvl", "tplc", "tentative" }, new[] { 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22 }),
        /* 3 */ new("multiLevelType", new[] { "val" }, NoKinds),
        /* 4 */ new("name", new[] { "val" }, NoKinds),
        /* 5 */ new("nsid", new[] { "val" }, NoKinds),
        /* 6 */ new("numStyleLink", new[] { "val" }, NoKinds),
        /* 7 */ new("styleLink", new[] { "val" }, NoKinds),
        /* 8 */ new("tmpl", new[] { "val" }, NoKinds),
        /* 9 */ new("abstractNumId", new[] { "val" }, NoKinds),
        /* 10 */ new("lvlOverride", new[] { "ilvl" }, new[] { 2, 23 }),
        /* 11 */ new("isLgl", new[] { "val" }, NoKinds),
        /* 12 */ new("legacy", new[] { "legacy", "legacySpace", "legacyIndent" }, NoKinds),
        /* 13 */ new("lvlJc", new[] { "val" }, NoKinds),
        /* 14 */ new("lvlPicBulletId", new[] { "val" }, NoKinds),
        /* 15 */ new("lvlRestart", new[] { "val" }, NoKinds),
        /* 16 */ new("lvlText", new[] { "val", "null" }, NoKinds),
        /* 17 */ new("numFmt", new[] { "val", "format" }, NoKinds),
        /* 18 */ new("pPr", NoNames, new[] { 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54 }),
        /* 19 */ new("pStyle", new[] { "val" }, NoKinds),
        /* 20 */ new("rPr", NoNames, new[] { 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 66, 67, 68, 69, 70, 71, 72, 73, 74, 75, 76, 77, 42, 78, 43, 79, 80, 81, 82, 83, 84, 85, 86, 87, 88 }),
        /* 21 */ new("start", new[] { "val" }, NoKinds),
        /* 22 */ new("suff", new[] { "val" }, NoKinds),
        /* 23 */ new("startOverride", new[] { "val" }, NoKinds),
        /* 24 */ new("adjustRightInd", new[] { "val" }, NoKinds),
        /* 25 */ new("autoSpaceDE", new[] { "val" }, NoKinds),
        /* 26 */ new("autoSpaceDN", new[] { "val" }, NoKinds),
        /* 27 */ new("bidi", new[] { "val" }, NoKinds),
        /* 28 */ new("contextualSpacing", new[] { "val" }, NoKinds),
        /* 29 */ new("framePr", new[] { "dropCap", "lines", "w", "h", "vSpace", "hSpace", "wrap", "hAnchor", "vAnchor", "x", "xAlign", "y", "yAlign", "hRule", "anchorLock" }, NoKinds),
        /* 30 */ new("ind", new[] { "left", "start", "leftChars", "startChars", "right", "end", "rightChars", "endChars", "hanging", "hangingChars", "firstLine", "firstLineChars" }, NoKinds),
        /* 31 */ new("jc", new[] { "val" }, NoKinds),
        /* 32 */ new("keepLines", new[] { "val" }, NoKinds),
        /* 33 */ new("keepNext", new[] { "val" }, NoKinds),
        /* 34 */ new("kinsoku", new[] { "val" }, NoKinds),
        /* 35 */ new("mirrorIndents", new[] { "val" }, NoKinds),
        /* 36 */ new("numPr", NoNames, new[] { 89, 90, 91, 92 }),
        /* 37 */ new("outlineLvl", new[] { "val" }, NoKinds),
        /* 38 */ new("overflowPunct", new[] { "val" }, NoKinds),
        /* 39 */ new("pBdr", NoNames, new[] { 93, 94, 95, 96, 97, 98 }),
        /* 40 */ new("pStyle", new[] { "val" }, NoKinds),
        /* 41 */ new("pageBreakBefore", new[] { "val" }, NoKinds),
        /* 42 */ new("shd", new[] { "val", "color", "themeColor", "themeTint", "themeShade", "fill", "themeFill", "themeFillTint", "themeFillShade" }, NoKinds),
        /* 43 */ new("snapToGrid", new[] { "val" }, NoKinds),
        /* 44 */ new("spacing", new[] { "before", "beforeLines", "beforeAutospacing", "after", "afterLines", "afterAutospacing", "line", "lineRule" }, NoKinds),
        /* 45 */ new("suppressAutoHyphens", new[] { "val" }, NoKinds),
        /* 46 */ new("suppressLineNumbers", new[] { "val" }, NoKinds),
        /* 47 */ new("suppressOverlap", new[] { "val" }, NoKinds),
        /* 48 */ new("tabs", NoNames, new[] { 99 }),
        /* 49 */ new("textAlignment", new[] { "val" }, NoKinds),
        /* 50 */ new("textDirection", new[] { "val" }, NoKinds),
        /* 51 */ new("textboxTightWrap", new[] { "val" }, NoKinds),
        /* 52 */ new("topLinePunct", new[] { "val" }, NoKinds),
        /* 53 */ new("widowControl", new[] { "val" }, NoKinds),
        /* 54 */ new("wordWrap", new[] { "val" }, NoKinds),
        /* 55 */ new("b", new[] { "val" }, NoKinds),
        /* 56 */ new("bCs", new[] { "val" }, NoKinds),
        /* 57 */ new("bdr", new[] { "val", "color", "themeColor", "themeTint", "themeShade", "sz", "space", "shadow", "frame" }, NoKinds),
        /* 58 */ new("caps", new[] { "val" }, NoKinds),
        /* 59 */ new("color", new[] { "val", "themeColor", "themeTint", "themeShade" }, NoKinds),
        /* 60 */ new("cs", new[] { "val" }, NoKinds),
        /* 61 */ new("dstrike", new[] { "val" }, NoKinds),
        /* 62 */ new("eastAsianLayout", new[] { "id", "combine", "combineBrackets", "vert", "vertCompress" }, NoKinds),
        /* 63 */ new("effect", new[] { "val" }, NoKinds),
        /* 64 */ new("em", new[] { "val" }, NoKinds),
        /* 65 */ new("emboss", new[] { "val" }, NoKinds),
        /* 66 */ new("fitText", new[] { "val", "id" }, NoKinds),
        /* 67 */ new("i", new[] { "val" }, NoKinds),
        /* 68 */ new("iCs", new[] { "val" }, NoKinds),
        /* 69 */ new("imprint", new[] { "val" }, NoKinds),
        /* 70 */ new("kern", new[] { "val" }, NoKinds),
        /* 71 */ new("lang", new[] { "val", "eastAsia", "bidi" }, NoKinds),
        /* 72 */ new("noProof", new[] { "val" }, NoKinds),
        /* 73 */ new("outline", new[] { "val" }, NoKinds),
        /* 74 */ new("position", new[] { "val" }, NoKinds),
        /* 75 */ new("rFonts", new[] { "hint", "ascii", "hAnsi", "eastAsia", "cs", "asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme" }, NoKinds),
        /* 76 */ new("rtl", new[] { "val" }, NoKinds),
        /* 77 */ new("shadow", new[] { "val" }, NoKinds),
        /* 78 */ new("smallCaps", new[] { "val" }, NoKinds),
        /* 79 */ new("spacing", new[] { "val" }, NoKinds),
        /* 80 */ new("specVanish", new[] { "val" }, NoKinds),
        /* 81 */ new("strike", new[] { "val" }, NoKinds),
        /* 82 */ new("sz", new[] { "val" }, NoKinds),
        /* 83 */ new("szCs", new[] { "val" }, NoKinds),
        /* 84 */ new("u", new[] { "val", "color", "themeColor", "themeTint", "themeShade" }, NoKinds),
        /* 85 */ new("vanish", new[] { "val" }, NoKinds),
        /* 86 */ new("vertAlign", new[] { "val" }, NoKinds),
        /* 87 */ new("w", new[] { "val" }, NoKinds),
        /* 88 */ new("webHidden", new[] { "val" }, NoKinds),
        /* 89 */ new("ilvl", new[] { "val" }, NoKinds),
        /* 90 */ new("ins", new[] { "author", "date", "w16du:dateUtc", "id" }, NoKinds),
        /* 91 */ new("numId", new[] { "val" }, NoKinds),
        /* 92 */ new("numberingChange", new[] { "original", "author", "date", "w16du:dateUtc", "id" }, NoKinds),
        /* 93 */ new("bar", new[] { "val", "color", "themeColor", "themeTint", "themeShade", "sz", "space", "shadow", "frame" }, NoKinds),
        /* 94 */ new("between", new[] { "val", "color", "themeColor", "themeTint", "themeShade", "sz", "space", "shadow", "frame" }, NoKinds),
        /* 95 */ new("bottom", new[] { "val", "color", "themeColor", "themeTint", "themeShade", "sz", "space", "shadow", "frame" }, NoKinds),
        /* 96 */ new("left", new[] { "val", "color", "themeColor", "themeTint", "themeShade", "sz", "space", "shadow", "frame" }, NoKinds),
        /* 97 */ new("right", new[] { "val", "color", "themeColor", "themeTint", "themeShade", "sz", "space", "shadow", "frame" }, NoKinds),
        /* 98 */ new("top", new[] { "val", "color", "themeColor", "themeTint", "themeShade", "sz", "space", "shadow", "frame" }, NoKinds),
        /* 99 */ new("tab", new[] { "val", "leader", "pos" }, NoKinds),
    };

    // The kind of a child of an element of this kind. Markup compatibility wrappers take their parent's kind, so what
    // they hold is read as the parent's content.
    private static int ChildKind(int kind, XElement child) {
        if (kind == UnknownKind) return UnknownKind;
        if (child.Name.Namespace == MarkupCompatibilityNamespace) {
            return child.Name.LocalName is "AlternateContent" or "Choice" or "Fallback" ? kind : UnknownKind;
        }
        if (child.Name.Namespace != NumberingNamespace) return UnknownKind;
        foreach (int candidate in NumberingKinds[kind].Children) {
            if (NumberingKinds[candidate].LocalName == child.Name.LocalName) return candidate;
        }
        return UnknownKind;
    }

    private sealed class NumberingKind {
        internal NumberingKind(string localName, string[] attributes, int[] children) {
            LocalName = localName;
            Attributes = attributes;
            Children = children;
        }

        internal string LocalName { get; }
        internal string Prefix => "w";
        internal string[] Attributes { get; }
        internal int[] Children { get; }

        internal XName AttributeName(string name) =>
            name.StartsWith("w16du:", StringComparison.Ordinal) ? DateUtcNamespace + name.Substring(6) : NumberingNamespace + name;

        internal string AttributePrefix(string name) => name.StartsWith("w16du:", StringComparison.Ordinal) ? "w16du" : "w";

        internal bool Knows(XName attribute) {
            foreach (string name in Attributes) {
                if (AttributeName(name) == attribute) return true;
            }
            return false;
        }
    }
}
