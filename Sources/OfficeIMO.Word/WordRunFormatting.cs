using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Resolves inherited Word run backgrounds without performing page layout or rendering.</summary>
internal static partial class WordRunFormatting {
    internal static string? ResolveRunShadingFillColorHex(WordParagraph paragraph) {
        RunPaintConversion? conversion = RunPaintConversions.Value;
        if (conversion == null)
            return ResolveShadingFillColorHex(ResolveRunShading(paragraph), paragraph._document);

        var key = new RunPaintKey(GetDirectRunProperties(paragraph), paragraph.CharacterStyleId, paragraph.ParagraphNode);
        lock (conversion.RunShadings) {
            if (conversion.RunShadings.TryGetValue(key, out string? cached)) return cached;
        }
        string? resolved = ResolveShadingFillColorHex(ResolveRunShading(paragraph), paragraph._document);
        lock (conversion.RunShadings) conversion.RunShadings[key] = resolved;
        return resolved;
    }

    /// <summary>Resolves an authored table, cell or run fill against its document theme without changing its XML.</summary>
    internal static string? ResolveShadingFillColorHex(OfficeXmlNode shading, WordDocument document) =>
        TryResolveShadingFillColor(shading, GetLiveColorScheme(document), out OfficeColor fill) ? fill.ToRgbHex() : null;

    internal static string? ResolveShadingBackgroundColorHex(OfficeXmlNode shading, WordDocument document) =>
        shading.IsNone || shading.WVal() == "nil" ? null :
            TryResolveShadingBackground(shading, GetLiveColorScheme(document), out OfficeColor background)
                ? background.ToRgbHex() : null;

    internal static string? ResolveShadingForegroundColorHex(OfficeXmlNode shading, WordDocument document) =>
        !shading.IsNone && TryResolveShadingForeground(shading, GetLiveColorScheme(document), out OfficeColor foreground)
            ? foreground.ToRgbHex() : null;

    internal static string? ResolveColorHex(OfficeXmlNode color, WordDocument? document) => color.IsNone ? null :
        ResolveThemeColor(color.WAttr("themeColor"), color.WAttr("themeTint"), color.WAttr("themeShade"),
            GetLiveColorScheme(document)) ?? color.WVal();

    internal static string? ResolveBorderColorHex(OfficeXmlNode border, WordDocument document) => border.IsNone ? null :
        ResolveThemeColor(border.WAttr("themeColor"), border.WAttr("themeTint"), border.WAttr("themeShade"),
            GetLiveColorScheme(document)) ?? border.WAttr("color");

    internal static string? ResolveThemeColorHex(string? themeColor, string? tint, string? shade, WordDocument? document) =>
        ResolveThemeColor(themeColor, tint, shade, GetLiveColorScheme(document));

    private static OfficeXmlNode GetLiveColorScheme(WordDocument? document) {
        if (document == null) return default;
        RunPaintConversion? conversion = RunPaintConversions.Value;
        if (conversion == null) return ReadDrawnColorScheme(document);
        lock (conversion.ColorSchemes) {
            if (!conversion.ColorSchemes.TryGetValue(document, out OfficeXmlNode scheme)) {
                scheme = ReadDrawnColorScheme(document);
                conversion.ColorSchemes.Add(document, scheme);
            }
            return scheme;
        }
    }

    // Word draws a document without a theme part in the colours of its own current theme.
    private static readonly Lazy<OfficeXmlTree> DefaultColorScheme = new(static () => CreateColorScheme(
        "dk1:000000 lt1:FFFFFF dk2:0E2841 lt2:E8E8E8 accent1:156082 accent2:E97132 accent3:196B24 accent4:0F9ED5 " +
            "accent5:A02B93 accent6:4EA72E hlink:467886 folHlink:96607D"));

    private static OfficeXmlTree CreateColorScheme(string slots) {
        byte[] markup = System.Text.Encoding.UTF8.GetBytes("<a:clrScheme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Office\">" +
            string.Concat(slots.Split(' ').Select(slot => slot.Split(':')).Select(slot => $"<a:{slot[0]}><a:srgbClr val=\"{slot[1]}\"/></a:{slot[0]}>")) + "</a:clrScheme>");
        return OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
    }

    private static OfficeXmlNode ReadDrawnColorScheme(WordDocument document) {
        OfficeXmlNode scheme = WordPackageView.For(document).Main is { } main && main.FirstPart(WordPackageView.ThemeRelationshipType) == null
            ? new OfficeXmlNode(DefaultColorScheme.Value, DefaultColorScheme.Value.Root) : ReadColorScheme(document);
        // The settings can give the text and background colors other places of the theme, for example light text on dark pages.
        OfficeXmlNode mapping = document.GetSettingsRoot().WChild("clrSchemeMapping");
        if (scheme.IsNone || mapping.IsNone) return scheme;
        string light1 = Slot("bg1", "lt1"), dark1 = Slot("t1", "dk1"), light2 = Slot("bg2", "lt2"), dark2 = Slot("t2", "dk2");
        if (light1 == "lt1" && dark1 == "dk1" && light2 == "lt2" && dark2 == "dk2") return scheme;
        string slots = string.Join(" ", new[] { ("lt1", light1), ("dk1", dark1), ("lt2", light2), ("dk2", dark2) }
            .Concat(new[] { "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink" }.Select(static slot => (slot, slot)))
            .Select(entry => (Slot: entry.Item1, Color: OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scheme, entry.Item2)))
            .Where(static entry => entry.Color.HasValue).Select(static entry => entry.Slot + ":" + entry.Color!.Value.ToRgbHex()));
        OfficeXmlTree mapped = CreateColorScheme(slots);
        return new OfficeXmlNode(mapped, mapped.Root);

        string Slot(string name, string usual) => mapping.WAttr(name) switch {
            "light1" => "lt1", "dark1" => "dk1", "light2" => "lt2", "dark2" => "dk2", { Length: > 0 } other => other, _ => usual
        };
    }

    internal static OfficeXmlNode ReadColorScheme(WordDocument document) {
        OfficeXmlNode theme = WordPackageView.For(document).Main?.FirstPart(WordPackageView.ThemeRelationshipType)?.Root ?? default;
        return theme.Child(WordXml.A, "themeElements").Child(WordXml.A, "clrScheme");
    }

    /// <summary>Resolves direct and styled highlighting, then table style and document defaults; explicit none stops inheritance.</summary>
    internal static string? ResolveRunHighlight(WordParagraph paragraph, string? tableStyleHighlight = null) {
        RunPaintConversion? conversion = RunPaintConversions.Value;
        if (conversion == null) return ResolveRunHighlightCore(paragraph, tableStyleHighlight);

        var key = (new RunPaintKey(GetDirectRunProperties(paragraph), paragraph.CharacterStyleId, paragraph.ParagraphNode), tableStyleHighlight);
        lock (conversion.RunHighlights) {
            if (conversion.RunHighlights.TryGetValue(key, out string? cached)) return cached;
        }
        string? resolved = ResolveRunHighlightCore(paragraph, tableStyleHighlight);
        lock (conversion.RunHighlights) conversion.RunHighlights[key] = resolved;
        return resolved;
    }

    private static string? ResolveRunHighlightCore(WordParagraph paragraph, string? tableStyleHighlight) {
        foreach (OfficeXmlNode properties in EnumerateRunPropertySources(paragraph, includeDocumentDefaults: false)) {
            string? highlight = ReadRunHighlight(properties);
            if (highlight != null) return highlight;
        }
        return tableStyleHighlight ?? ReadRunHighlight(GetDocumentDefaultRunProperties(paragraph));
    }

    internal static string? ReadRunHighlight(OfficeXmlNode properties) {
        string? token = properties.WChild("highlight").WVal();
        return string.IsNullOrEmpty(token) ? null : token;
    }

    private static OfficeXmlNode ResolveRunShading(WordParagraph paragraph) {
        foreach (OfficeXmlNode properties in EnumerateRunPropertySources(paragraph)) {
            OfficeXmlNode shading = properties.WChild("shd");
            if (!shading.IsNone) return shading;
        }
        return default;
    }

    internal static OfficeXmlNode GetDirectRunProperties(WordParagraph paragraph) =>
        paragraph.Hyperlink?.PropertiesNode ?? paragraph.DirectRunPropertiesNode;

    private static IEnumerable<OfficeXmlNode> EnumerateRunPropertySources(WordParagraph paragraph, bool includeDocumentDefaults = true) {
        OfficeXmlNode direct = GetDirectRunProperties(paragraph);
        if (!direct.IsNone) yield return direct;
        foreach (OfficeXmlNode properties in EnumerateRunStyleProperties(paragraph)) yield return properties;
        foreach (OfficeXmlNode properties in EnumerateTableRunPropertySources(paragraph)) yield return properties;
        if (includeDocumentDefaults) {
            OfficeXmlNode defaults = GetDocumentDefaultRunProperties(paragraph);
            if (!defaults.IsNone) yield return defaults;
        }
    }

    /// <summary>
    /// The run property sources of a paragraph's run, highest precedence first: direct formatting, the character and
    /// paragraph style chains, the table style cascade and the document defaults.
    /// </summary>
    internal static IEnumerable<OfficeXmlNode> EnumerateEffectiveRunPropertySources(WordParagraph paragraph) {
        OfficeXmlNode direct = GetDirectRunProperties(paragraph);
        if (!direct.IsNone) yield return direct;
        foreach (OfficeXmlNode properties in EnumerateRunStyleProperties(paragraph)) yield return properties;
        foreach (OfficeXmlNode properties in EnumerateTableRunPropertySources(paragraph.ParagraphNode, GetStylesRoot(paragraph._document))) yield return properties;
        OfficeXmlNode defaults = GetDocumentDefaultRunProperties(paragraph);
        if (!defaults.IsNone) yield return defaults;
    }

    /// <summary>
    /// The paragraph property sources of a paragraph, highest precedence first: direct formatting, the paragraph style
    /// chain, the table style cascade and the document defaults.
    /// </summary>
    internal static IEnumerable<OfficeXmlNode> EnumerateEffectiveParagraphPropertySources(WordParagraph paragraph) {
        OfficeXmlNode node = paragraph.ParagraphNode;
        OfficeXmlNode direct = node.WChild("pPr");
        if (!direct.IsNone) yield return direct;
        OfficeXmlNode styles = GetStylesRoot(paragraph._document);
        foreach (OfficeXmlNode style in GetStyleChain(styles, paragraph.StyleId, "paragraph")) {
            OfficeXmlNode properties = style.WChild("pPr");
            if (!properties.IsNone) yield return properties;
        }
        foreach (OfficeXmlNode properties in EnumerateTableRunPropertySources(node, styles, "pPr")) yield return properties;
        OfficeXmlNode defaults = styles.WChild("docDefaults").WChild("pPrDefault").WChild("pPr");
        if (!defaults.IsNone) yield return defaults;
    }

    internal static OfficeXmlNode GetDocumentDefaultRunProperties(WordParagraph paragraph) =>
        GetStylesRoot(paragraph._document).WChild("docDefaults").WChild("rPrDefault").WChild("rPr");

    internal static IEnumerable<OfficeXmlNode> EnumerateRunStyleProperties(WordParagraph paragraph) {
        OfficeXmlNode styles = GetStylesRoot(paragraph._document);
        foreach (OfficeXmlNode style in GetStyleChain(styles, paragraph.CharacterStyleId, "character")
                     .Concat(GetStyleChain(styles, GetParagraphStyleId(paragraph), "paragraph"))) {
            OfficeXmlNode properties = style.WChild("rPr");
            if (!properties.IsNone) yield return properties;
        }
    }

    private static bool TryResolveShadingFillColor(
        OfficeXmlNode shading,
        OfficeXmlNode colorScheme,
        out OfficeColor fillColor) {
        fillColor = OfficeColor.White;
        if (shading.IsNone || shading.WVal() == "nil") {
            return false;
        }

        string pattern = Attribute(shading, "val") ?? "clear";
        bool hasBackground = TryResolveShadingBackground(shading, colorScheme, out OfficeColor background);
        if (pattern.Equals("clear", StringComparison.OrdinalIgnoreCase)) {
            if (hasBackground) {
                fillColor = background;
            }
            return hasBackground;
        }

        OfficeColor foreground = TryResolveShadingForeground(shading, colorScheme, out OfficeColor resolvedForeground)
            ? resolvedForeground : OfficeColor.Black;
        fillColor = ResolvePatternedShadingColor(pattern, foreground, hasBackground ? background : OfficeColor.White);
        return true;
    }

    internal static OfficeColor ResolvePatternedShadingColor(string pattern, OfficeColor foreground, OfficeColor background) =>
        pattern.Equals("solid", StringComparison.OrdinalIgnoreCase)
            ? foreground
            : BlendShadingPattern(foreground, background, ResolveShadingPatternForegroundRatio(pattern));

    private static bool TryResolveShadingForeground(OfficeXmlNode shading, OfficeXmlNode colorScheme, out OfficeColor foreground) {
        string? resolvedThemeForeground = ResolveThemeColor(
            Attribute(shading, "themeColor"),
            Attribute(shading, "themeTint"),
            Attribute(shading, "themeShade"),
            colorScheme);
        return OfficeColor.TryParse(resolvedThemeForeground, OfficeColorSyntax.Hex, out foreground)
            || OfficeColor.TryParse(Attribute(shading, "color"), OfficeColorSyntax.Hex, out foreground);
    }

    private static bool TryResolveShadingBackground(OfficeXmlNode shading, OfficeXmlNode colorScheme, out OfficeColor background) {
        string? resolvedThemeBackground = ResolveThemeColor(
            Attribute(shading, "themeFill"),
            Attribute(shading, "themeFillTint"),
            Attribute(shading, "themeFillShade"),
            colorScheme);
        if (OfficeColor.TryParse(resolvedThemeBackground, OfficeColorSyntax.Hex, out background)) {
            return true;
        }

        return OfficeColor.TryParse(Attribute(shading, "fill"), OfficeColorSyntax.Hex, out background);
    }

    private static double ResolveShadingPatternForegroundRatio(string pattern) {
        if (pattern.StartsWith("pct", StringComparison.OrdinalIgnoreCase) &&
            int.TryParse(pattern.Substring(3), out int percentage)) {
            return percentage switch {
                12 => 0.125d,
                37 => 0.375d,
                62 => 0.625d,
                87 => 0.875d,
                _ => Math.Max(0d, Math.Min(1d, percentage / 100d))
            };
        }

        return pattern.StartsWith("thin", StringComparison.OrdinalIgnoreCase)
            ? 0.25d
            : 0.5d;
    }

    private static OfficeColor BlendShadingPattern(OfficeColor foreground, OfficeColor background, double foregroundRatio) {
        double backgroundRatio = 1d - foregroundRatio;
        return OfficeColor.FromRgb(
            (byte)Math.Round(foreground.R * foregroundRatio + background.R * backgroundRatio),
            (byte)Math.Round(foreground.G * foregroundRatio + background.G * backgroundRatio),
            (byte)Math.Round(foreground.B * foregroundRatio + background.B * backgroundRatio));
    }

    private static string? ResolveThemeColor(string? themeColor, string? tint, string? shade, OfficeXmlNode colorScheme) {
        OfficeColor? resolvedColor = OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(colorScheme, themeColor);
        if (!resolvedColor.HasValue) {
            return null;
        }

        return ApplyWordThemeTransforms(resolvedColor.Value, tint, shade).ToRgbHex();
    }

    // WordprocessingML shades and tints a theme colour through its luminance and keeps the hue and saturation, unlike DrawingML,
    // which mixes the colour with black or white.
    internal static OfficeColor ApplyWordThemeTransforms(OfficeColor color, string? tint, string? shade) {
        OfficeColor transformed = color;
        if (TryParseHexByte(shade, out int shadeValue)) {
            double amount = Math.Max(0D, Math.Min(255D, shadeValue)) / 255D;
            transformed = OfficeColorTransforms.SpreadsheetTint(transformed, amount - 1D);
        }

        if (TryParseHexByte(tint, out int tintValue)) {
            double inputRatio = Math.Max(0D, Math.Min(255D, tintValue)) / 255D;
            transformed = OfficeColorTransforms.SpreadsheetTint(transformed, 1D - inputRatio);
        }

        return transformed;
    }

    private static string? Attribute(OfficeXmlNode element, string name) {
        foreach (OfficeXmlAttribute attribute in element.Attributes()) {
            if (string.Equals(attribute.LocalName, name, StringComparison.Ordinal)) return attribute.Value;
        }
        return null;
    }

    private static bool TryParseHexByte(string? value, out int result) {
        result = 0;
        return !string.IsNullOrWhiteSpace(value) && int.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out result);
    }
}
