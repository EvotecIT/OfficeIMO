using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

/// <summary>Writes the DrawingML paragraphs of a diagram's shape as the Word paragraphs that look the same.</summary>
internal sealed class WordSmartArtText {
    private const string Bullet = "\u2022";
    private readonly OfficeXmlNode _fontReference;
    private readonly OfficeXmlNode _colorScheme;
    private readonly OfficeColor _color;
    private readonly double _scale, _lineReduction;

    internal WordSmartArtText(OfficeXmlNode textColors, OfficeXmlNode fontReference, OfficeXmlNode colorScheme, double scale, double lineReduction) {
        _fontReference = fontReference;
        _colorScheme = colorScheme;
        _scale = scale;
        _lineReduction = lineReduction;
        // The colours of the diagram come before the text colour of the shape's style.
        _color = Resolve(textColors) ?? Resolve(fontReference) ?? OfficeColor.Black;
    }

    private OfficeColor? Resolve(OfficeXmlNode owner) => owner.IsNone ? null : OfficeXmlThemeColors.ResolveColor(owner, _colorScheme);

    /// <summary>Whether text has formatting that <see cref="TryAddParagraph"/> leaves out.</summary>
    internal static bool LosesFormatting(OfficeXmlNode text) {
        OfficeXmlNode body = text.Child(A, "bodyPr");
        return ParseBoolean(body.Attr("anchorCtr")) == true || body.Attr("vertOverflow") is not (null or "overflow") || body.Int32Attr("numCol") is > 1 ||
            body.Attr("vert") is not (null or "horz" or "vert" or "vert270") || body.Child(A, "prstTxWarp").Attr("prst") is not (null or "textNoShape") || HasVisibleDepth(body) ||
            text.Child(A, "lstStyle").Elements().Any(level => level.LocalName != "extLst") ||
            text.Elements(A, "p").Any(paragraph => LosesParagraphFormatting(paragraph.Child(A, "pPr"))) ||
            text.Descendants(A, "t").Any(run => run.InnerText.IndexOf('\t') >= 0 || LosesRunFormatting(run.Parent.Child(A, "rPr")));
    }

    private static bool LosesParagraphFormatting(OfficeXmlNode paragraph) =>
        paragraph.Attr("algn") is not (null or "l" or "ctr" or "r" or "just") ||
        paragraph.Child(A, "defRPr") is { Exists: true } defaults && (defaults.HasAttributes || defaults.HasChildren()) ||
        paragraph.Child(A, "buAutoNum").Exists || paragraph.Child(A, "buBlip").Exists ||
        paragraph.Child(A, "buChar").Exists && (paragraph.Child(A, "buClr").Exists || paragraph.Child(A, "buSzPts").Exists ||
            paragraph.Child(A, "buSzPct").Attr("val") is not (null or "100000" or "100%") || HasUnknownBullet(paragraph));

    private static bool LosesRunFormatting(OfficeXmlNode run) =>
        // Superscript and subscript are drawn at the usual heights only.
        run.Attr("baseline") is not (null or "0" or "0%" or "30000" or "30%" or "-25000" or "-25%") ||
        run.Attr("u") is not (null or "none" or "sng") || run.Attr("strike") is not (null or "noStrike" or "sngStrike") ||
        run.Child(A, "solidFill").HasDescendant(A, "alpha") ||
        run.Child(A, "ln") is { Exists: true } outline && outline.Elements().Any(paint => paint.LocalName.EndsWith("Fill", StringComparison.Ordinal) && paint.LocalName != "noFill") ||
        run.Child(A, "effectLst").HasChildren() || run.Child(A, "effectDag").HasChildren() ||
        run.Elements().Any(child => child.LocalName is "noFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill" or "highlight" or "uFill" or "hlinkClick");

    /// <summary>Whether a bevel, a contour or a camera beside the front shows the depth of a shape or a text. Other settings change nothing seen from the front.</summary>
    internal static bool HasVisibleDepth(OfficeXmlNode owner) {
        OfficeXmlNode shape = owner.Child(A, "sp3d"), bevel = shape.Child(A, "bevelT"), camera = owner.Child(A, "scene3d").Child(A, "camera");
        return bevel.Exists && bevel.Attr("w") != "0" && bevel.Attr("h") != "0" || shape.Int64Attr("contourW") is > 0L ||
            camera.Attr("prst") is not (null or "orthographicFront") || camera.Child(A, "rot") is { Exists: true } turn && new[] { "lat", "lon", "rev" }.Any(name => turn.Attr(name) is not (null or "0"));
    }

    // A symbol font decides which character a bullet shows.
    private static bool HasUnknownBullet(OfficeXmlNode paragraph) =>
        paragraph.Child(A, "buFont").Attr("typeface") is { Length: > 0 } font && OfficeSymbolFontEncoding.IsSymbolFont(font) && !OfficeSymbolFontEncoding.IsKnown(font);

    /// <summary>Adds the Word paragraph, or returns false when the source has other content than text.</summary>
    internal bool TryAddParagraph(OfficeXmlNode content, OfficeXmlNode source, bool spaceBefore, bool spaceAfter) {
        OfficeXmlNode properties = source.Child(A, "pPr");
        OfficeXmlNode paragraph = content.Append(content.CreateElement(W, "p"));
        OfficeXmlNode target = paragraph.Append(paragraph.CreateElement(W, "pPr"));
        double size = source.DescendantElements().Where(node => node.Is(A, "rPr") || node.Is(A, "endParaRPr"))
            .Select(node => node.Int32Attr("sz")).Where(value => value is > 0).DefaultIfEmpty(1800).Max()!.Value / 100D;
        OfficeXmlNode spacing = target.Append(target.CreateElement(W, "spacing"));
        SetTwips(spacing, "before", spaceBefore ? GetSpace("spcBef") : 0D);
        SetTwips(spacing, "after", spaceAfter ? GetSpace("spcAft") : 0D);
        OfficeXmlNode line = properties.Child(A, "lnSpc");
        if (line.Child(A, "spcPts").Int32Attr("val") is int exact) {
            SetTwips(spacing, "line", exact / 100D);
            spacing.SetAttribute(W, "lineRule", "exact");
        } else {
            SetTwips(spacing, "line", 12D * Math.Max(0.1D, (ReadShare(line.Child(A, "spcPct")) ?? 1D) - _lineReduction));
            spacing.SetAttribute(W, "lineRule", "auto");
        }
        double left = Math.Max(0L, properties.Int64Attr("marL") ?? 0L) / 12700D, first = (properties.Int64Attr("indent") ?? 0L) / 12700D;
        OfficeXmlNode indent = target.Append(target.CreateElement(W, "ind"));
        SetTwips(indent, "left", left);
        SetTwips(indent, "right", Math.Max(0L, properties.Int64Attr("marR") ?? 0L) / 12700D);
        // The first line hangs no further than the edge of the frame.
        SetTwips(indent, first < 0D ? "hanging" : "firstLine", first < 0D ? Math.Min(-first, left) : first);
        // The margins of right-to-left text change sides, as in Word. Left and right alignment do not, but in Word they do.
        bool rightToLeft = ParseBoolean(properties.Attr("rtl")) == true;
        if (rightToLeft) AddSwitch(target, "bidi", "1");
        target.Append(target.CreateElement(W, "jc")).SetAttribute(W, "val", properties.Attr("algn") switch {
            "ctr" => "center", "just" or "justLow" or "dist" or "thaiDist" => "both", "r" => rightToLeft ? "left" : "right", _ => rightToLeft ? "right" : "left"
        });
        // The end of the paragraph sets the height of one without text.
        SetSize(target.Append(target.CreateElement(W, "rPr")), source.Child(A, "endParaRPr"));
        string? bulletFont = properties.Child(A, "buFont").Attr("typeface");
        string? bullet = properties.Child(A, "buBlip").Exists ? Bullet : properties.Child(A, "buChar").Attr("char");
        if (bullet == Bullet || HasUnknownBullet(properties)) (bullet, bulletFont) = (bullet == null ? null : Bullet, null);
        bool bulleted = false;
        foreach (OfficeXmlNode child in source.Elements()) {
            if (child.Is(A, "pPr") || child.Is(A, "endParaRPr")) continue;
            if (!child.Is(A, "r") && !child.Is(A, "br") && !child.Is(A, "fld")) return false;
            OfficeXmlNode runProperties = child.Child(A, "rPr");
            if (!bulleted && bullet is { Length: > 0 }) {
                OfficeXmlNode marker = AddRun(runProperties, bulletFont, isBullet: true);
                marker.Append(marker.CreateElement(W, "t")).SetInnerText(bullet);
                marker.Append(marker.CreateElement(W, "tab"));
            }
            bulleted = true;
            if (child.Is(A, "br")) {
                OfficeXmlNode lineBreak = AddRun(runProperties);
                lineBreak.Append(lineBreak.CreateElement(W, "br"));
                continue;
            }
            foreach ((string part, bool complexScript) in SplitComplexScript(child.Child(A, "t").InnerText)) {
                OfficeXmlNode run = AddRun(runProperties, complexScript: complexScript);
                OfficeXmlNode text = run.Append(run.CreateElement(W, "t"));
                text.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                text.SetInnerText(part);
            }
        }
        return true;

        double GetSpace(string name) {
            OfficeXmlNode space = properties.Child(A, name);
            if (space.Child(A, "spcPts").Int32Attr("val") is int points) return points / 100D;
            // A share counts from the height of a line, which is a fifth more than the size of its font.
            return (ReadShare(space.Child(A, "spcPct")) ?? 0D) * size * _scale * 1.2D;
        }

        static double? ReadShare(OfficeXmlNode node) => ReadPercent(node.Attr("val")) is >= 0D and var share ? share : null;

        static void SetTwips(OfficeXmlNode node, string name, double points) =>
            node.SetAttribute(W, name, ((int)Math.Round(Math.Max(0D, Math.Min(points, 1584D)) * 20D)).ToString(CultureInfo.InvariantCulture));

        OfficeXmlNode AddRun(OfficeXmlNode runProperties, string? font = null, bool complexScript = false, bool isBullet = false) {
            OfficeXmlNode run = paragraph.Append(paragraph.CreateElement(W, "r"));
            OfficeXmlNode format = run.Append(run.CreateElement(W, "rPr"));
            OfficeXmlNode fonts = format.Append(format.CreateElement(W, "rFonts"));
            SetFace("latin", "HAnsi", "asciiTheme", "ascii");
            SetFace("latin", "HAnsi", "hAnsiTheme", "hAnsi");
            SetFace("ea", "EastAsia", "eastAsiaTheme", "eastAsia");
            // A right-to-left run takes the font of complex scripts for all of its text, also for text in Latin letters.
            if (rightToLeft && !complexScript) SetFace("latin", "HAnsi", "cstheme", "cs");
            else SetFace("cs", "Bidi", "cstheme", "cs");
            if (rightToLeft) AddSwitch(format, "rtl", "1");
            if (complexScript) AddSwitch(format, "cs", "1");
            foreach (string suffix in new[] { "", "Cs" }) {
                AddSwitch(format, "b" + suffix, runProperties.Attr("b"));
                AddSwitch(format, "i" + suffix, runProperties.Attr("i"));
            }
            // A gradient reads as its first colour.
            OfficeColor color = Resolve(runProperties.Child(A, "solidFill")) ?? Resolve(runProperties.Child(A, "gradFill").Child(A, "gsLst").Child(A, "gs")) ?? _color;
            format.Append(format.CreateElement(W, "color")).SetAttribute(W, "val", $"{color.R:X2}{color.G:X2}{color.B:X2}");
            SetSize(format, runProperties);
            if (runProperties.Int32Attr("spc") is int spacing and not 0)
                format.Append(format.CreateElement(W, "spacing")).SetAttribute(W, "val", ((int)Math.Round(spacing * _scale / 5D)).ToString(CultureInfo.InvariantCulture));
            // Office kerns from 12 points when the text does not say from which size.
            format.Append(format.CreateElement(W, "kern")).SetAttribute(W, "val", Math.Max(0, (runProperties.Int32Attr("kern") ?? 1200) / 50).ToString(CultureInfo.InvariantCulture));
            if (runProperties.Attr("u") is { } underline && underline != "none")
                format.Append(format.CreateElement(W, "u")).SetAttribute(W, "val", "single");
            if (isBullet) return run;
            AddSwitch(format, "strike", runProperties.Attr("strike") is { } strike && strike != "noStrike" ? "1" : "0");
            if (runProperties.Attr("cap") is "all" or "small")
                AddSwitch(format, runProperties.Attr("cap") == "all" ? "caps" : "smallCaps", "1");
            if (ReadPercent(runProperties.Attr("baseline")) is { } raised && raised != 0D)
                format.Append(format.CreateElement(W, "vertAlign")).SetAttribute(W, "val", raised > 0D ? "superscript" : "subscript");
            return run;

            // Each script takes its own font of the run, or that of the theme fonts the shape's style names.
            void SetFace(string script, string themeScript, string themeAttribute, string attribute) {
                string? face = font ?? runProperties.Child(A, script).Attr("typeface");
                bool named = face is { Length: > 0 } && face[0] != '+';
                bool major = face?.StartsWith("+mj", StringComparison.Ordinal) ?? _fontReference.Attr("idx") == "major";
                fonts.SetAttribute(W, named ? attribute : themeAttribute, named ? face : (major ? "major" : "minor") + themeScript);
            }
        }

        void SetSize(OfficeXmlNode format, OfficeXmlNode runProperties) {
            int halfPoints = (int)Math.Round((runProperties.Int32Attr("sz") ?? size * 100D) * _scale / 50D);
            foreach (string name in new[] { "sz", "szCs" })
                format.Append(format.CreateElement(W, name)).SetAttribute(W, "val", Math.Max(2, Math.Min(halfPoints, 3276)).ToString(CultureInfo.InvariantCulture));
        }

        static void AddSwitch(OfficeXmlNode format, string name, string? value) =>
            format.Append(format.CreateElement(W, name)).SetAttribute(W, "val", ParseBoolean(value) == true ? "1" : "0");
    }

    internal static double? ReadPercent(string? text) => text == null ? null
        : double.TryParse(text.TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out double value) && Math.Abs(value) < 1E9D
            ? value / (text.EndsWith("%", StringComparison.Ordinal) ? 100D : 100000D) : null;

    /// <summary>Whether Word treats a character as part of a complex script.</summary>
    internal static bool IsComplexScript(char value) =>
        value is >= '\u0590' and <= '\u0DFF' or >= '\u0E00' and <= '\u0EFF' or >= '\uFB1D' and <= '\uFDFF' or >= '\uFE70' and <= '\uFEFF';

    /// <summary>
    /// Splits text where it changes to or from a complex script, which a drawing recognizes by its characters and Word markup by
    /// the run. The spaces between its words are not part of it.
    /// </summary>
    private static IEnumerable<(string Text, bool ComplexScript)> SplitComplexScript(string text) {
        int start = 0;
        for (int index = 1; index < text.Length; index++) {
            if (IsComplexScript(text[index]) == IsComplexScript(text[index - 1])) continue;
            yield return (text.Substring(start, index - start), IsComplexScript(text[start]));
            start = index;
        }
        yield return (text.Substring(start), text.Length > 0 && IsComplexScript(text[start]));
    }
}
